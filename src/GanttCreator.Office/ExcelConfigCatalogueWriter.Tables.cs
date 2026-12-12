using System.Globalization;
using GanttCreator.Core;
using Microsoft.Office.Interop.Excel;
using Excel = Microsoft.Office.Interop.Excel;

namespace GanttCreator.Office;

public partial class ExcelConfigCatalogueWriter
{
    /// <summary>
    /// Rewrites a contract table's body in place when the live table already
    /// matches the contract shape: the approved headers in order, a data body,
    /// and the contract anchor. Returns <see langword="false"/> when any of that
    /// is untrue, and the caller then takes the delete-and-recreate path, which
    /// restores the shape, the anchor and the Text format together.
    /// </summary>
    /// <param name="table">The live table, or null when absent.</param>
    /// <param name="anchor">The contract anchor address.</param>
    /// <param name="headers">The contract header row, in order.</param>
    /// <param name="rows">The rows to write.</param>
    /// <param name="formatValueColumnAsText">
    /// Whether the last column holds free text that must be formatted as Text
    /// before the write (the settings table's Value column).
    /// </param>
    /// <param name="growInPlace">
    /// Whether a table that holds fewer rows than <paramref name="rows"/> may be
    /// resized to fit them instead of regenerated. Only the per-chart override
    /// table asks for it: its height follows how many settings that chart
    /// overrides (ADR-0078 D7), and regenerating it would refocus the ribbon on
    /// every plot-date or size edit. A shrink is still regenerated, because the
    /// vacated cells would otherwise survive outside the table.
    /// </param>
    /// <returns>Whether the body was rewritten in place.</returns>
    /// <remarks>
    /// The in-place path exists because deleting and re-adding a table
    /// perturbs the host's selection context, and a full ribbon rebuild that
    /// follows such a write activates Excel's contextual Table Design tab
    /// (ADR-0007 D4a; ADR-0058 amendment). The observable contract, including
    /// the exact approved key set, is unchanged: <paramref name="rows"/> is the
    /// same payload the delete-and-recreate path would write.
    /// </remarks>
    private bool TryRewriteTableInPlace(
        ListObject? table,
        string anchor,
        string[] headers,
        List<object?[]> rows,
        bool formatValueColumnAsText,
        bool growInPlace = false)
    {
        if (table is null || rows.Count == 0)
        {
            return false;
        }

        List<string> liveHeaders = ReadHeaders(table);
        if (liveHeaders.Count != headers.Length || rows[0].Length != liveHeaders.Count)
        {
            return false;
        }

        for (int index = 0; index < liveHeaders.Count; index++)
        {
            if (!string.Equals(liveHeaders[index], headers[index], StringComparison.Ordinal))
            {
                return false;
            }
        }

        // The anchor is checked before anything is mutated: a table that sits off the contract
        // anchor must be regenerated, not resized and then refused.
        (int anchorRow, int anchorColumn) = ParseAnchor(anchor);
        if (GetTableOrigin(table) != (anchorRow, anchorColumn))
        {
            return false;
        }

        int liveRowCount = ReadBodyRows(table).Count;
        if (liveRowCount != rows.Count)
        {
            // A chart's override table legitimately changes height: it carries only the keys that
            // chart overrides (ADR-0078 D7), so a plot-date edit writes four rows and a size edit
            // eight. Deleting and re-adding the table to follow that would perturb the host's
            // selection context and refocus the ribbon (ADR-0007 D4a) — the flicker the in-place
            // path exists to prevent. Growing the body therefore resizes the live table. A shrink
            // still regenerates, because Excel leaves the vacated cells behind and only the
            // delete-and-recreate path clears them.
            if (!growInPlace || rows.Count < liveRowCount)
            {
                return false;
            }

            Excel.Range? tableRange = GetTableRange(table);
            if (tableRange is null)
            {
                return false;
            }

            ResizeTable(table, GetResizedRange(tableRange, rows.Count + 1, headers.Length));
        }

        Excel.Range? body = GetTableBody(table);
        if (body is null)
        {
            return false;
        }

        if (formatValueColumnAsText)
        {
            // Format BEFORE writing: a General-format cell re-reads
            // "10/01/2025" under the host locale and stores a serial, which is
            // the defect the recreate path avoids by formatting after the
            // table is added (R5.6d).
            ListColumns columns = table.ListColumns;
            if (columns.Count >= headers.Length)
            {
                ListColumn? valueColumn = GetColumnAt(columns, headers.Length);
                if (valueColumn is not null)
                {
                    ApplyTextFormat(valueColumn);
                }
            }
        }

        SetBodyValues(body, rows);
        return true;
    }

    /// <summary>
    /// Writes the five contract tables in order, stopping at the first
    /// failure, and records each table's extent as it is written.
    /// </summary>
    /// <param name="config">The configuration worksheet.</param>
    /// <param name="preservation">The captured user content to preserve.</param>
    /// <param name="written">Receives each written table's extent range.</param>
    private void WriteContractTables(
        Worksheet config,
        CataloguePreservation preservation,
        Dictionary<string, Excel.Range> written)
    {
        _ = WriteOrReplaceTable(
            config,
            GanttCatalogues.TypesAnchor,
            GanttCatalogues.TypesTableName,
            GanttCatalogues.TypesHeaders,
            BuildTypeRows(),
            written);
        _ = WriteOrReplaceTable(
            config,
            GanttCatalogues.StylesAnchor,
            GanttCatalogues.StylesTableName,
            GanttCatalogues.StylesHeaders,
            BuildStyleRows(preservation.UserStyleRows),
            written);
        _ = WriteOrReplaceTable(
            config,
            GanttCatalogues.MetricsAnchor,
            GanttCatalogues.MetricsTableName,
            GanttCatalogues.MetricsHeaders,
            BuildMetricRows(),
            written);
        _ = WriteOrReplaceTable(
            config,
            GanttCatalogues.SettingsAnchor,
            GanttCatalogues.SettingsTableName,
            GanttCatalogues.SettingsHeaders,
            BuildSettingRows(preservation.Settings),
            written);
        _ = WriteOrReplaceTable(
            config,
            GanttCatalogues.ConfigAnchor,
            GanttCatalogues.ConfigTableName,
            GanttCatalogues.ConfigHeaders,
            BuildConfigRows(preservation.WorkbookId),
            written);
    }

    /// <summary>
    /// Builds themed style rows: catalogue order, edited colours applied to
    /// matching built-ins, preserved user rows appended verbatim.
    /// </summary>
    /// <param name="request">The validated theme edit.</param>
    /// <param name="preservation">The captured user content to preserve.</param>
    /// <returns>The style payload rows.</returns>
    private static List<object?[]> BuildThemedStyleRows(
        ThemeEditRequest request,
        CataloguePreservation preservation)
    {
        Dictionary<string, ThemeStyleEdit> edits = new(StringComparer.Ordinal);
        foreach (ThemeStyleEdit edit in request.StyleEdits)
        {
            edits[edit.StyleKey] = edit;
        }

        // Parse existing user custom style rows into mutable dictionaries.
        Dictionary<string, List<object?>> customStyles = new Dictionary<string, List<object?>>(StringComparer.Ordinal);
        foreach (object?[] row in preservation.UserStyleRows)
        {
            string key = ToText(row[0]);
            customStyles[key] = [.. row.Cast<object?>()];
        }

        // Apply custom style edits: create, rename, delete.
        foreach (CustomStyleEdit custom in request.CustomStyleEdits ?? [])
        {
            switch (custom.Operation)
            {
                case CustomStyleOperation.Create:
                    if (customStyles.ContainsKey(custom.StyleKey))
                    {
                        continue;
                    }
                    customStyles[custom.StyleKey] = BuildCustomStyleRow(custom);
                    break;

                case CustomStyleOperation.Rename:
                    if (!customStyles.TryGetValue(custom.StyleKey, out List<object?>? existing))
                    {
                        continue;
                    }
                    _ = customStyles.Remove(custom.StyleKey);
                    List<object?> renamed = BuildCustomStyleRow(custom, existing);
                    customStyles[custom.NewStyleKey ?? custom.StyleKey] = renamed;
                    break;

                case CustomStyleOperation.Update:
                    if (!customStyles.TryGetValue(custom.StyleKey, out List<object?>? existingUpdate))
                    {
                        continue;
                    }
                    List<object?> updated = BuildCustomStyleRow(custom, existingUpdate);
                    customStyles[custom.StyleKey] = updated;
                    break;

                case CustomStyleOperation.Delete:
                    _ = customStyles.Remove(custom.StyleKey);
                    break;
                default:
                    break;
            }
        }

        List<object?[]> rows = [];
        foreach (GanttStylePreset preset in GanttCatalogues.StylePresets)
        {
            if (edits.TryGetValue(preset.StyleKey, out ThemeStyleEdit? edit))
            {
                rows.Add(
                [
                    preset.StyleKey,
                    preset.DisplayName,
                    edit.FillColour,
                    edit.StrokeColour,
                    preset.HatchPattern.ToString(),
                    preset.HatchPitchPt,
                    preset.HatchLinePt,
                    edit.TextColour,
                    preset.StandardOutlinePt,
                    preset.ActivityHeightPt,
                    preset.MilestoneSizePt,
                    preset.DefaultLabelPosition.ToString(),
                    string.Join(
                        " ",
                        preset.AllowedLabelPositions
                            .Select(position => position.ToString())
                            .OrderBy(name => name, StringComparer.Ordinal)),
                    preset.ColourCapability.ToString(),
                    (GanttStyleDashPolicy.IsUserEditable(preset.StyleKey)
                        ? edit.StrokeDash ?? preset.StrokeDash
                        : preset.StrokeDash).ToString(),
                    edit.HatchBackgroundColour.Length == 0
                        ? preset.HatchBackgroundColour
                        : edit.HatchBackgroundColour,
                ]);
            }
            else
            {
                rows.Add(
                [
                    preset.StyleKey,
                    preset.DisplayName,
                    preset.FillColour,
                    preset.StrokeColour,
                    preset.HatchPattern.ToString(),
                    preset.HatchPitchPt,
                    preset.HatchLinePt,
                    preset.TextColour,
                    preset.StandardOutlinePt,
                    preset.ActivityHeightPt,
                    preset.MilestoneSizePt,
                    preset.DefaultLabelPosition.ToString(),
                    string.Join(
                        " ",
                        preset.AllowedLabelPositions
                            .Select(position => position.ToString())
                            .OrderBy(name => name, StringComparer.Ordinal)),
                    preset.ColourCapability.ToString(),
                    preset.StrokeDash.ToString(),
                    preset.HatchBackgroundColour,
                ]);
            }
        }

        // Append custom styles in their dictionary order (insertion order).
        // Normalize every row to the contract column count so a user row read
        // back from the worksheet (which may carry fewer columns than the
        // current header set) cannot overrun the write matrix.
        foreach (List<object?> customRow in customStyles.Values)
        {
            rows.Add(NormalizeRow(customRow, GanttCatalogues.StylesHeaders.Length));
        }

        return rows;
    }

    /// <summary>
    /// Copies <paramref name="source"/> into an array of exactly
    /// <paramref name="columnCount"/> columns, padding short rows with
    /// <see cref="string.Empty"/> and truncating long rows. Used to normalize
    /// user content read back from the worksheet before it is written into the
    /// rectangular <see cref="WriteOrReplaceTable"/> matrix.
    /// </summary>
    private static object?[] NormalizeRow(IReadOnlyList<object?> source, int columnCount)
    {
        object?[] result = new object?[columnCount];
        for (int column = 0; column < columnCount; column++)
        {
            result[column] = column < source.Count ? source[column] ?? string.Empty : string.Empty;
        }
        return result;
    }

    /// <summary>
    /// Builds a style row array for a custom style create, rename, or update.
    /// </summary>
    /// <remarks>
    /// <para>
    /// A null optional member on the edit means <b>not carried</b>, so the
    /// stored value is preserved. An earlier revision rebuilt the row from
    /// hard-coded catalogue defaults and back-filled the gaps with
    /// <c>??=</c>: the fresh defaults were never null, so the back-fill never
    /// fired and an update that changed one colour silently reset the style's
    /// pattern, outline width, sizes, and label vocabulary to the catalogue
    /// defaults. This version starts from the stored row and overlays only the
    /// members the edit actually carries.
    /// </para>
    /// <para>
    /// A create has no stored row, so the catalogue defaults supply the
    /// starting point for the members the edit does not carry.
    /// </para>
    /// </remarks>
    /// <param name="custom">The validated custom style edit.</param>
    /// <param name="existingRow">The stored row for an update or rename, or null for a create.</param>
    /// <returns>The style payload row.</returns>
    private static List<object?> BuildCustomStyleRow(
        CustomStyleEdit custom,
        List<object?>? existingRow = null)
    {
        List<object?> row = existingRow is null
            ? []
            : [.. existingRow];

        // A stored row read back from an older sheet may be short; pad it so
        // the column assignments below cannot overrun it.
        while (row.Count < GanttCatalogues.StylesHeaders.Length)
        {
            row.Add(string.Empty);
        }

        row[0] = custom.NewStyleKey ?? custom.StyleKey;
        row[1] = custom.DisplayName ?? ToText(row[1]);
        row[2] = custom.FillColour;
        row[3] = custom.StrokeColour;
        row[15] = custom.HatchBackgroundColour ?? ToText(row[15]);
        row[5] = ToDoubleOrDefault(row[5], "HatchPitchPt");
        row[6] = ToDoubleOrDefault(row[6], "HatchLinePt");
        row[7] = custom.TextColour;
        row[8] = custom.StandardOutlinePt ?? ToDoubleOrDefault(row[8], "StandardOutlinePt");
        row[9] = custom.ActivityHeightPt ?? ToDoubleOrDefault(row[9], "ActivityHeightPt");
        row[10] = custom.MilestoneSizePt ?? ToDoubleOrDefault(row[10], "MilestoneSizePt");

        // The pattern, the default label position, and the permitted label
        // set are preserved from the stored row unless the edit carries them.
        row[4] = custom.HatchPattern?.ToString()
            ?? ToTextOrDefault(row[4], GanttHatchPattern.None.ToString());

        row[11] = custom.DefaultLabelPosition?.ToString()
            ?? ToTextOrDefault(row[11], GanttLabelPosition.Auto.ToString());

        row[12] = custom.AllowedLabelPositions is { } allowed
            ? string.Join(
                " ",
                allowed.Select(position => position.ToString())
                    .OrderBy(name => name, StringComparer.Ordinal))
            : ToTextOrDefault(row[12], GanttLabelPosition.Auto.ToString());

        // The capability is PRESERVED, not recomputed. It governs which
        // per-row colour overrides the row validator permits, so an update
        // must not change it as a side effect of a colour edit. A create has
        // no stored capability, so it takes the code-owned default: a custom
        // style defines the whole colour scheme, so the row's own colour
        // columns are not overridable. The hatch pattern lives in its own
        // column and needs no capability bit.
        EntityColourCapability storedCapability =
            Enum.TryParse(
                ToText(row[13]),
                ignoreCase: false,
                out EntityColourCapability parsedCapability)
                ? parsedCapability
                : EntityColourCapability.StyleDefined;
        row[13] = storedCapability.ToString();

        // The dash follows the same "not carried means preserve" rule as the
        // pattern: an edit that changes one colour must not reset the style's
        // stroke type to the built-in default.
        row[14] = custom.StrokeDash?.ToString()
            ?? ToTextOrDefault(row[14], GanttStrokeDash.Solid.ToString());

        return row;
    }

    /// <summary>
    /// Returns a cell's numeric value, or the catalogue default for the named
    /// metric when the cell is absent or unparseable.
    /// </summary>
    /// <param name="cell">The stored cell value.</param>
    /// <param name="tokenName">The catalogue metric token name.</param>
    /// <returns>The stored value, or the token's default.</returns>
    private static double ToDoubleOrDefault(object? cell, string tokenName) =>
        ToNumberOrDefault(cell, GanttCatalogues.MetricDefault(tokenName));

    /// <summary>
    /// Returns a numeric cell's value, or the supplied fallback when the cell
    /// is absent or unparseable.
    /// </summary>
    /// <param name="cell">The stored cell value.</param>
    /// <param name="fallback">The value used when the cell carries no number.</param>
    /// <returns>The cell's value, or the fallback.</returns>
    private static double ToNumberOrDefault(object? cell, double fallback) =>
        cell switch
        {
            double number => number,
            not null when double.TryParse(
                cell.ToString(),
                NumberStyles.Float,
                CultureInfo.InvariantCulture,
                out double parsed) => parsed,
            _ => fallback,
        };

    /// <summary>
    /// Returns a cell's text, or the supplied fallback when the cell is empty.
    /// </summary>
    /// <param name="cell">The stored cell value.</param>
    /// <param name="fallback">The value used when the cell carries no text.</param>
    /// <returns>The cell's text, or the fallback.</returns>
    private static string ToTextOrDefault(object? cell, string fallback)
    {
        string text = ToText(cell);
        return text.Length > 0 ? text : fallback;
    }

    /// <summary>
    /// Builds the themed setting rows: every catalogue setting, with the edited
    /// chart-chrome colour where the request carries one and the preserved
    /// workbook value otherwise.
    /// </summary>
    /// <param name="request">The validated theme edit.</param>
    /// <param name="preservation">The captured user content to preserve.</param>
    /// <returns>The settings payload rows.</returns>
    /// <remarks>
    /// The chart title, the time scale, the margins, and every other setting
    /// the user configured are preserved from the sheet, not regenerated from
    /// the catalogue: a colour change must not silently reset the rest of the
    /// workbook's configuration.
    /// </remarks>
    private static List<object?[]> BuildThemedSettingRows(
        ThemeEditRequest request,
        CataloguePreservation preservation)
    {
        List<object?[]> rows = [];
        foreach (GanttSettingDefinition setting in GanttCatalogues.Settings)
        {
            string? edited = null;
            _ = request.ChromeColourEdits?.TryGetValue(setting.Key, out edited);

            string value = edited
                ?? (preservation.Settings.TryGetValue(setting.Key, out string? preserved)
                    ? preserved
                    : setting.DefaultValue);

            rows.Add([setting.Key, value]);
        }

        return rows;
    }

    /// <summary>
    /// Builds themed metric rows: catalogue order, edited defaults applied.
    /// Names, minima and maxima are never edited; only the default moves.
    /// </summary>
    /// <param name="request">The validated theme edit.</param>
    /// <returns>The metric payload rows.</returns>
    private static List<object?[]> BuildThemedMetricRows(ThemeEditRequest request)
    {
        List<object?[]> rows = [];
        foreach (GanttMetricToken token in GanttCatalogues.Metrics)
        {
            double value = request.MetricEdits.TryGetValue(token.Name, out double edited)
                ? edited
                : token.DefaultValue;
            rows.Add([token.Name, value, token.Minimum, token.Maximum]);
        }

        return rows;
    }

    /// <summary>
    /// Deletes the named table when it exists, then writes the header row
    /// plus the data rows as one array assignment and creates the table over
    /// the extent (one Add call). Mutates only the configuration worksheet.
    /// </summary>
    /// <param name="config">The configuration worksheet.</param>
    /// <param name="anchor">The anchor cell (e.g. <c>"A1"</c>).</param>
    /// <param name="tableName">The contract table name.</param>
    /// <param name="headers">The contract header row.</param>
    /// <param name="dataRows">The data rows (already merged with user content).</param>
    /// <param name="written">
    /// Optional dictionary that records the extent written for each table, so
    /// the rollback can clear the cells a deleted table left behind. The extent
    /// is recorded before the table is added, because the add is the call the
    /// host is most likely to refuse.
    /// </param>
    /// <returns>The extent range written.</returns>
    private Excel.Range WriteOrReplaceTable(
        Worksheet config,
        string anchor,
        string tableName,
        string[] headers,
        List<object?[]> dataRows,
        Dictionary<string, Excel.Range>? written = null)
    {
        ListObject? existing = FindTable(config, tableName);
        existing?.Delete();


        (int anchorRow, int anchorColumn) = ParseAnchor(anchor);
        int rowCount = dataRows.Count + 1;
        int columnCount = headers.Length;
        Excel.Range anchorCell = GetCellRange(config, anchorRow, anchorColumn);
        Excel.Range extent = GetResizedRange(anchorCell, rowCount, columnCount);

        // CA1814: Excel's Range.Value2 accepts only a rectangular object
        // array (a COM SAFEARRAY of VARIANT); the multidimensional form is
        // the requirement, not a style choice.
#pragma warning disable CA1814
        object[,] matrix = new object[rowCount, columnCount];
#pragma warning restore CA1814
        for (int column = 0; column < columnCount; column++)
        {
            matrix[0, column] = headers[column];
        }

        for (int row = 0; row < dataRows.Count; row++)
        {
            for (int column = 0; column < columnCount; column++)
            {
                matrix[row + 1, column] = dataRows[row][column] ?? string.Empty;
            }
        }

        extent.Value2 = matrix;
        ListObjects listObjects = GetListObjects(config);

        // Record the extent before the add: if the add is what the host
        // refuses, the rollback still needs to know which cells this call
        // wrote so it can clear them.
        written?[tableName] = extent;

        ListObject table = AddTable(listObjects, extent);
        table.Name = tableName;

        // The settings table's Value column holds free text, including plot
        // dates such as "10/01/2025". Written into a General-format cell via
        // Value2, Excel re-reads that text under the host locale and stores
        // the serial it parsed (45931 = 1 Oct 2025 for a US host); the next
        // read then returns the coerced value and the UK date is lost before
        // the parser ever sees it. Formatting the column as Text AFTER the
        // table is created stores the text verbatim, which is the only form
        // the parser can parse deterministically.
        // This is a best-effort operation; if the range is not available (e.g.
        // in tests with fakes), we skip formatting rather than failing.
        // The settings table's Value column (2) and the chart-override table's SettingValue
        // column (3) hold free text, including plot dates such as "10/01/2025". Written into
        // a General-format cell via Value2, Excel re-reads that text under the host locale
        // and stores the serial it parsed (45931 = 1 Oct 2025 for a US host); the next read
        // then returns the coerced value and the UK date is lost before the parser sees it.
        // The old guard required three columns on the settings table, so the formatting
        // never ran and every chart-appearance editor surfaced the coercion as an error.
        int textColumn = tableName switch
        {
            GanttCatalogues.SettingsTableName => 2,
            GanttCatalogues.ChartSettingsTableName => 3,
            _ => 0,
        };
        if (textColumn > 0)
        {
#pragma warning disable CA1031 // Best-effort formatting: any COM exception is swallowed
            try
            {
                ListColumns? listColumns = table.ListColumns;
                if (listColumns is not null && listColumns.Count >= textColumn)
                {
                    ListColumn? valueColumn = GetColumnAt(listColumns, textColumn);
                    if (valueColumn is not null)
                    {
                        ApplyTextFormat(valueColumn);
                    }
                }
            }
            catch (Exception)
            {
                // Best-effort: formatting failed (e.g. in tests with fakes).
                // The write still succeeds; the parser will handle legacy formats.
            }
#pragma warning restore CA1031
        }

        return extent;
    }


    /// <summary>
    /// Builds the <c>tblGanttTypes</c> data rows from the code-owned type
    /// catalogue. No user content exists on this table by contract.
    /// </summary>
    /// <returns>The data rows.</returns>
    private static List<object?[]> BuildTypeRows() =>
    [
        .. GanttCatalogues.TypeRows
            .Select(row => new object?[]
            {
                row.TypeName,
                row.DisplayName,
                row.Kind,
                row.DateMode,
                row.DefaultStyleKey,
                row.ColourCapability,
                row.RequiresStyleKey,
                row.AllowedLabelPositions,
            }),
    ];

    /// <summary>
    /// Builds the <c>tblGanttStyles</c> data rows: the built-in presets plus
    /// the preserved user rows (ADR-0007 D4).
    /// </summary>
    /// <param name="userRows">The preserved non-built-in rows.</param>
    /// <returns>The data rows.</returns>
    private static List<object?[]> BuildStyleRows(IReadOnlyList<object?[]> userRows)
    {
        List<object?[]> rows =
        [
            .. GanttCatalogues.StylePresets
                .Select(preset => new object?[]
                {
                    preset.StyleKey,
                    preset.DisplayName,
                    preset.FillColour,
                    preset.StrokeColour,
                    preset.HatchPattern.ToString(),
                    preset.HatchPitchPt,
                    preset.HatchLinePt,
                    preset.TextColour,
                    preset.StandardOutlinePt,
                    preset.ActivityHeightPt,
                    preset.MilestoneSizePt,
                    preset.DefaultLabelPosition.ToString(),
                    string.Join(
                        " ",
                        preset.AllowedLabelPositions
                            .Select(position => position.ToString())
                            .OrderBy(name => name, StringComparer.Ordinal)),
                    preset.ColourCapability.ToString(),
                    preset.StrokeDash.ToString(),
                    preset.HatchBackgroundColour,
                }),
        ];
        foreach (object?[] userRow in userRows)
        {
            rows.Add(NormalizeRow(userRow, GanttCatalogues.StylesHeaders.Length));
        }
        return rows;
    }

    /// <summary>
    /// Builds the <c>tblGanttMetrics</c> data rows. No user content exists
    /// on this table by contract.
    /// </summary>
    /// <returns>The data rows.</returns>
    private static List<object?[]> BuildMetricRows() =>
    [
        .. GanttCatalogues.Metrics
            .Select(metric => new object?[]
            {
                metric.Name,
                metric.DefaultValue,
                metric.Minimum,
                metric.Maximum,
            }),
    ];

    /// <summary>
    /// Builds the <c>tblGanttSettings</c> data rows: present values win and
    /// absent keys get the schema-v2 code default, so the table always holds
    /// exactly the approved key set (ADR-0007 D2/D3 and ADR-0014). A legacy
    /// blank <c>ChartTitle</c> is replaced with the approved nonblank default;
    /// valid user title and visibility values survive regeneration. A key that
    /// is not in the approved set is not carried forward: the reader validates
    /// the exact key set, so preserving an unapproved key would leave the
    /// workbook permanently unreadable after every regeneration.
    /// </summary>
    /// <param name="existing">The preserved key/value map.</param>
    /// <returns>The data rows.</returns>
    private static List<object?[]> BuildSettingRows(IReadOnlyDictionary<string, string> existing)
    {
        List<object?[]> rows = [];
        foreach (GanttSettingDefinition setting in GanttCatalogues.Settings)
        {
            string value = existing.TryGetValue(setting.Key, out string? preserved) ? preserved : setting.DefaultValue;
            if (setting.Key == "ChartTitle" && string.IsNullOrWhiteSpace(value))
            {
                value = setting.DefaultValue;
            }

            rows.Add([setting.Key, value]);
        }

        return rows;
    }

    /// <summary>
    /// Builds the <c>tblGanttConfig</c> data rows: the schema version, the
    /// catalogue hash, the preserved-or-new workbook ID, and the add-in
    /// version last used.
    /// </summary>
    /// <param name="existingWorkbookId">The preserved workbook ID, or <see langword="null"/>.</param>
    /// <returns>The data rows.</returns>
    private static List<object?[]> BuildConfigRows(string? existingWorkbookId)
    {
        string? workbookId = existingWorkbookId;
        if (string.IsNullOrWhiteSpace(workbookId))
        {
            workbookId = Guid.NewGuid().ToString("D", CultureInfo.InvariantCulture);
        }

        return
        [
            [GanttCatalogues.ConfigSchemaVersionKey, GanttSchemaVersion.CurrentSchemaVersion.ToString(CultureInfo.InvariantCulture)],
            [GanttCatalogues.ConfigCatalogueHashKey, GanttCatalogues.ComputeCatalogueHash()],
            [GanttCatalogues.ConfigWorkbookIdKey, workbookId],
            [GanttCatalogues.ConfigAddInVersionKey, VersionInfo.SemanticVersion],
        ];
    }

    /// <summary>
    /// Converts cell text: <see langword="null"/> and Excel error values
    /// become empty; everything else is invariant text.
    /// </summary>
    /// <param name="value">The cell value.</param>
    /// <returns>The text.</returns>
    private static string ToText(object? value) =>
        value switch
        {
            null => string.Empty,
            string text => text,
            double number when double.IsNaN(number) || double.IsInfinity(number) => string.Empty,
            bool flag => flag ? "TRUE" : "FALSE",
            _ => Convert.ToString(value, CultureInfo.InvariantCulture) ?? string.Empty,
        };

    /// <summary>
    /// Parses an A1-style anchor (e.g. <c>"A1"</c>, <c>"AB20"</c>) into
    /// one-based row and column indices, culture-invariant.
    /// </summary>
    /// <param name="anchor">The anchor address.</param>
    /// <returns>The (row, column) pair.</returns>
    private static (int Row, int Column) ParseAnchor(string anchor)
    {
        int letterCount = 0;
        while (letterCount < anchor.Length && char.IsAsciiLetterUpper(anchor[letterCount]))
        {
            letterCount++;
        }

        int column = 0;
        for (int index = 0; index < letterCount; index++)
        {
            column = (column * 26) + anchor[index] - 'A' + 1;
        }

        int row = int.Parse(
            anchor[letterCount..],
            NumberStyles.None,
            CultureInfo.InvariantCulture);
        return (row, column);
    }

}
