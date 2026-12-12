using System.Globalization;
using GanttCreator.Core;
using Microsoft.Office.Interop.Excel;
using Excel = Microsoft.Office.Interop.Excel;

namespace GanttCreator.Office;

/// <summary>
/// Live <see cref="IConfigCatalogueReader"/> over the Excel application
/// object. Bulk-reads the five required catalogue tables on the
/// <c>_GanttCreatorConfig</c> worksheet, plus the optional per-chart override table
/// when it exists, via one <c>DataBodyRange.Value2</c> call per table, and validates
/// them against the code-owned Core catalogue (ADR-0007 D2/D6/D7). Never writes
/// cells, creates sheets, or changes application state.
/// </summary>
/// <param name="application">
/// The Excel application object (for example <c>ExcelDnaUtil.Application</c>), or
/// <see langword="null"/> when the host supplied none (unit tests, non-Excel
/// host). A foreign object fails the interface cast and degrades to the
/// no-active-workbook refusal with no mutation.
/// </param>
/// <param name="trace">
/// Optional technical-record sink that receives one record naming the refusing
/// table and its actual and expected row counts. Absent (or failed) tracing
/// degrades to no record, never to a thrown error.
/// </param>
/// <remarks>
/// <para>
/// COM ownership: every proxy is held in a local and used without chained
/// member expressions, matching <see cref="ExcelGanttTableReader"/>. The
/// <c>internal virtual</c> accessors isolate the COM parameterised
/// properties (indexers), so contract tests can substitute them (CS0855);
/// the real behaviour is exercised by the tagged live-Office integration
/// test.
/// </para>
/// <para>
/// Validation order (checklist D): locate every expected table and its
/// headers first, then validate row counts, then validate cell contents,
/// then compare the stored hash. The first mismatch short-circuits with the
/// exact typed refusal.
/// </para>
/// </remarks>
public partial class ExcelConfigCatalogueReader(object? application, Action<string>? trace = null) : IConfigCatalogueReader
{
    private readonly Application? _application = application as Application;

    // A refusal is one sentence to the user, and before this sink existed the
    // diagnostics log carried only "refused=RowCountMismatch" - no table, no
    // counts. That is exactly what made the 2026-11-27 repair loop ("Fix says 1
    // repaired, Refresh refuses again") impossible to attribute from the log, so
    // the reader now records the table it refused on.
    private readonly Action<string>? _trace = trace;

    /// <summary>
    /// The body-row count <c>tblGanttConfig</c> must carry (ADR-0007 D6).
    /// </summary>
    private const int _configRowCount = 4;

    /// <inheritdoc />
    public ConfigReadOutcome Read()
    {
        Application? application = _application;
        if (application is null)
        {
            return ConfigReadOutcome.Refused(ConfigReadRefusalReason.NoActiveWorkbook);
        }

        // One proxy per local: no chained member expressions
        // (docs/02-ARCHITECTURE.md COM ownership).
        Workbook? workbook = application.ActiveWorkbook;
        if (workbook is null)
        {
            return ConfigReadOutcome.Refused(ConfigReadRefusalReason.NoActiveWorkbook);
        }

        Sheets sheets = workbook.Sheets;
        Worksheet? config = FindConfigSheet(sheets);
        if (config is null)
        {
            return ConfigReadOutcome.Refused(ConfigReadRefusalReason.ConfigSheetMissing);
        }

        // Bulk-read every table first through the seams; validation below
        // is pure (no COM) and short-circuits on the first mismatch.
        if (ReadTable(config, GanttCatalogues.TypesTableName, GanttCatalogues.TypesHeaders, out List<object?[]> typeRows) is { } found)
        {
            return ConfigReadOutcome.Refused(found, GanttCatalogues.TypesTableName);
        }

        if (ReadTable(config, GanttCatalogues.StylesTableName, GanttCatalogues.StylesHeaders, out List<object?[]> styleRows) is { } stylesFound)
        {
            return ConfigReadOutcome.Refused(stylesFound, GanttCatalogues.StylesTableName);
        }

        if (ReadTable(config, GanttCatalogues.MetricsTableName, GanttCatalogues.MetricsHeaders, out List<object?[]> metricRows) is { } metricsFound)
        {
            return ConfigReadOutcome.Refused(metricsFound, GanttCatalogues.MetricsTableName);
        }

        if (ReadTable(config, GanttCatalogues.SettingsTableName, GanttCatalogues.SettingsHeaders, out List<object?[]> settingRows) is { } settingsFound)
        {
            return ConfigReadOutcome.Refused(settingsFound, GanttCatalogues.SettingsTableName);
        }

        // The per-chart override table is optional (ADR-0078 D7): an absent table is the
        // version-31 shape and means "no overrides", not damage. Any other read fault
        // (header drift, a host refusal) still refuses, because a table that exists must
        // be the contract table.
        if (ReadTable(
                config,
                GanttCatalogues.ChartSettingsTableName,
                GanttCatalogues.ChartSettingsHeaders,
                out List<object?[]> chartSettingRows) is { } chartSettingsFound
            && chartSettingsFound != ConfigReadRefusalReason.TableMissing)
        {
            return ConfigReadOutcome.Refused(chartSettingsFound, GanttCatalogues.ChartSettingsTableName);
        }

        if (ReadTable(config, GanttCatalogues.ConfigTableName, GanttCatalogues.ConfigHeaders, out List<object?[]> configRows) is { } configFound)
        {
            return ConfigReadOutcome.Refused(configFound, GanttCatalogues.ConfigTableName);
        }

        // Validated in contract order, one step at a time rather than as a
        // chain, so every refusal can name the table and the counts behind it.
        if (ValidateTypes(typeRows) is { } typesRefusal)
        {
            return RefuseWithEvidence(typesRefusal, GanttCatalogues.TypesTableName, typeRows.Count, GanttCatalogues.TypeRows.Count);
        }

        if (ValidateStyles(styleRows, out GanttStyleRegistry? styles) is { } stylesRefusal)
        {
            return RefuseWithEvidence(stylesRefusal, GanttCatalogues.StylesTableName, styleRows.Count, GanttCatalogues.StylePresets.Count);
        }

        if (ValidateMetrics(metricRows) is { } metricsRefusal)
        {
            return RefuseWithEvidence(metricsRefusal, GanttCatalogues.MetricsTableName, metricRows.Count, GanttCatalogues.Metrics.Count);
        }

        if (ValidateSettings(settingRows, out Dictionary<string, string>? settings) is { } settingsRefusal)
        {
            return RefuseWithEvidence(settingsRefusal, GanttCatalogues.SettingsTableName, settingRows.Count, GanttCatalogues.Settings.Count);
        }

        if (ValidateChartSettings(chartSettingRows, out Dictionary<GanttChartId, IReadOnlyDictionary<string, string>>? chartSettings) is { } chartSettingsRefusal)
        {
            // The override table has no fixed row count, so there is no count
            // evidence to log; the table attribution is the evidence.
            return ConfigReadOutcome.Refused(chartSettingsRefusal, GanttCatalogues.ChartSettingsTableName);
        }

        if (ValidateConfig(configRows, out string? workbookId) is { } configRefusal)
        {
            return RefuseWithEvidence(configRefusal, GanttCatalogues.ConfigTableName, configRows.Count, _configRowCount);
        }

        // Project themed metric DefaultValues from the validated sheet rows.
        // ValidateMetrics already confirmed each DefaultValue is a finite double
        // inside [Minimum, Maximum], so projection here cannot fail.
        Dictionary<string, double> metrics = new Dictionary<string, double>(StringComparer.Ordinal);
        for (int index = 0; index < metricRows.Count; index++)
        {
            object?[] row = metricRows[index];
            if (TryCellDouble(row[1], out double value) && double.IsFinite(value))
            {
                metrics[ToText(row[0])] = value;
            }
        }

        return ConfigReadOutcome.Ok(workbookId!, settings!, styles!, metrics) with
        {
            ChartSettings = chartSettings!,
        };
    }

    /// <inheritdoc />
    public ConfigSchemaObservation? ObserveSchema()
    {
        Application? application = _application;
        if (application is null)
        {
            return null;
        }

        Workbook? workbook = application.ActiveWorkbook;
        if (workbook is null)
        {
            return null;
        }

        Sheets sheets = workbook.Sheets;
        Worksheet? config = FindConfigSheet(sheets);
        if (config is null)
        {
            return null;
        }

        // A header fault is not a settings-only bump, so every table must read.
        // Returning null keeps the checker on the structural repair path rather
        // than letting an additive rewrite mask another table's damage.
        if (ReadTable(config, GanttCatalogues.TypesTableName, GanttCatalogues.TypesHeaders, out List<object?[]> typeRows) is not null
            || ReadTable(config, GanttCatalogues.StylesTableName, GanttCatalogues.StylesHeaders, out List<object?[]> styleRows) is not null
            || ReadTable(config, GanttCatalogues.MetricsTableName, GanttCatalogues.MetricsHeaders, out List<object?[]> metricRows) is not null
            || ReadTable(config, GanttCatalogues.SettingsTableName, GanttCatalogues.SettingsHeaders, out List<object?[]> settingRows) is not null
            || ReadTable(config, GanttCatalogues.ConfigTableName, GanttCatalogues.ConfigHeaders, out List<object?[]> configRows) is not null)
        {
            return null;
        }

        // ADR-0073's additive write rewrites tblGanttSettings and tblGanttConfig
        // only. An observation therefore has to prove that the settings row set -
        // or the stored version and hash - is the ONLY thing that can be wrong.
        // Every other RowCountMismatch arm this reader owns would survive that
        // write untouched: a styles table short of a built-in preset, a ragged
        // style, settings or config row. Claiming "additive" for one of those is
        // what made a live one-step-older workbook need two Fixes - the first
        // repaired the settings rows and the refusal came back verbatim, because
        // the fault had never been in the settings table (owner report
        // 2026-11-27).
        if (typeRows.Count != GanttCatalogues.TypeRows.Count
            || metricRows.Count != GanttCatalogues.Metrics.Count
            || styleRows.Count < GanttCatalogues.StylePresets.Count
            || !EveryRowHasAtLeast(styleRows, GanttCatalogues.StylesHeaders.Length)
            || !EveryRowHasAtLeast(settingRows, GanttCatalogues.SettingsHeaders.Length)
            || !EveryRowHasAtLeast(configRows, GanttCatalogues.ConfigHeaders.Length))
        {
            return null;
        }

        int? storedVersion = null;
        foreach (object?[] row in configRows)
        {
            if (string.Equals(
                    ToText(row.ElementAtOrDefault(0)),
                    GanttCatalogues.ConfigSchemaVersionKey,
                    StringComparison.Ordinal)
                && int.TryParse(
                    ToText(row.ElementAtOrDefault(1)),
                    NumberStyles.Integer,
                    CultureInfo.InvariantCulture,
                    out int parsed)
                && parsed > 0)
            {
                storedVersion = parsed;
                break;
            }
        }

        if (storedVersion is null)
        {
            return null;
        }

        string[] keys =
        [
            .. settingRows
                .Select(row => ToText(row.ElementAtOrDefault(0)))
                .Where(key => key.Length > 0),
        ];
        return new ConfigSchemaObservation(storedVersion.Value, keys);
    }

    /// <summary>
    /// Finds <c>_GanttCreatorConfig</c> by exact name. Chart sheets are
    /// skipped via the worksheet cast.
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
    /// Finds a table by exact name on the configuration worksheet.
    /// </summary>
    /// <param name="config">The configuration worksheet.</param>
    /// <param name="tableName">The contract table name.</param>
    /// <returns>The table, or <see langword="null"/>.</returns>
    private ListObject? FindTable(Worksheet config, string tableName)
    {
        ListObjects listObjects = GetListObjects(config);
        int count = listObjects.Count;
        for (int index = 1; index <= count; index++)
        {
            ListObject table = GetTableAt(listObjects, index);
            if (string.Equals(table.Name, tableName, StringComparison.OrdinalIgnoreCase))
            {
                return table;
            }
        }

        return null;
    }

    /// <summary>
    /// Bulk-reads one catalogue table's headers and body through the seams
    /// into 0-based row arrays. Validates the table's existence and headers;
    /// row counts and cell contents are validated later against the Core
    /// catalogue.
    /// </summary>
    /// <param name="config">The configuration worksheet.</param>
    /// <param name="tableName">The contract table name.</param>
    /// <param name="expectedHeaders">The contract header row.</param>
    /// <param name="rows">The body rows; empty on a refusal.</param>
    /// <returns>
    /// The refusal reason when the table is missing or header-mismatched;
    /// otherwise <see langword="null"/> with the rows populated.
    /// </returns>
    private ConfigReadRefusalReason? ReadTable(
        Worksheet config,
        string tableName,
        string[] expectedHeaders,
        out List<object?[]> rows)
    {
        rows = [];
        ListObject? table = FindTable(config, tableName);
        if (table is null)
        {
            return ConfigReadRefusalReason.TableMissing;
        }

        ListColumns columns = table.ListColumns;
        int columnCount = columns.Count;
        if (columnCount != expectedHeaders.Length)
        {
            return ConfigReadRefusalReason.HeaderMismatch;
        }

        for (int index = 1; index <= columnCount; index++)
        {
            ListColumn column = GetColumnAt(columns, index);
            if (!string.Equals(column.Name, expectedHeaders[index - 1], StringComparison.Ordinal))
            {
                return ConfigReadRefusalReason.HeaderMismatch;
            }
        }

        Excel.Range? body = GetTableBody(table);
        if (body is null)
        {
            return null;
        }

        object? raw = GetBodyValues(body);
        foreach (object?[] row in ExcelValue2Matrix.ReadRows(raw))
        {
            rows.Add(row);
        }

        return null;
    }

    /// <summary>
    /// Records one refusal with the table and the counts behind it, then returns
    /// the typed refusal unchanged.
    /// </summary>
    /// <remarks>
    /// The user-facing message names only the reason, so without this record a
    /// repair loop could not be attributed: "config refused=RowCountMismatch"
    /// was the whole log for a fault that had never been in the settings table.
    /// </remarks>
    /// <param name="refusal">The refusal reason the validation produced.</param>
    /// <param name="tableName">The catalogue table that was refused.</param>
    /// <param name="actualRows">The body rows the table actually carried.</param>
    /// <param name="expectedRows">The body rows the contract requires.</param>
    /// <returns>The refusal outcome, unchanged.</returns>
    private ConfigReadOutcome RefuseWithEvidence(
        ConfigReadRefusalReason refusal,
        string tableName,
        int actualRows,
        int expectedRows)
    {
        _trace?.Invoke(string.Create(
            CultureInfo.InvariantCulture,
            $"gantt.config refused={refusal} table={tableName} rows={actualRows} expected={expectedRows}"));
        return ConfigReadOutcome.Refused(refusal, tableName);
    }

    /// <summary>
    /// Determines whether every row carries at least the contract's cells.
    /// </summary>
    /// <param name="rows">The body rows.</param>
    /// <param name="width">The number of cells the contract defines.</param>
    /// <returns><see langword="true"/> when no row is ragged.</returns>
    private static bool EveryRowHasAtLeast(List<object?[]> rows, int width)
    {
        foreach (object?[] row in rows)
        {
            if (row.Length < width)
            {
                return false;
            }
        }

        return true;
    }

    /// <summary>
    /// Determines whether a setting key carries a boolean value
    /// (<c>TRUE</c>/<c>FALSE</c>). The typed/free-text keys are
    /// <c>ChartTitle</c>, <c>TimeScale</c>, <c>PeriodLabelFormat</c>,
    /// <c>LegendPosition</c>, <c>PlotStartMode</c>, and
    /// <c>PlotFinishMode</c> (ADR-0007 D3 and ADR-0014).
    /// </summary>
    /// <param name="key">The setting key.</param>
    /// <returns><see langword="true"/> for the boolean-valued keys.</returns>
    private static bool IsBooleanSetting(string key) =>
        key is "ShowTitle"
            or "ExportIncludeDataPanel"
            or "ExportIncludeLegend"
            or "AlternateBanding";

    /// <summary>
    /// Determines whether a row matches the expected cells exactly
    /// (Ordinal text comparison).
    /// </summary>
    /// <param name="row">The read row.</param>
    /// <param name="expected">The expected cell texts.</param>
    /// <returns><see langword="true"/> when every cell matches.</returns>
    private static bool RowMatches(object?[] row, string[] expected)
    {
        if (row.Length < expected.Length)
        {
            return false;
        }

        for (int index = 0; index < expected.Length; index++)
        {
            if (!CellMatches(row[index], expected[index]))
            {
                return false;
            }
        }

        return true;
    }

    /// <summary>
    /// Determines whether a cell holds the expected text: an exact Ordinal
    /// match for strings, an exact invariant match for finite numbers.
    /// </summary>
    /// <param name="cell">The cell value.</param>
    /// <param name="expected">The expected text.</param>
    /// <returns><see langword="true"/> when the cell matches.</returns>
    private static bool CellMatches(object? cell, string expected) =>
        cell switch
        {
            null => expected.Length == 0,
            string text => string.Equals(text, expected, StringComparison.Ordinal),
            double number => string.Equals(
                number.ToString("R", CultureInfo.InvariantCulture),
                expected,
                StringComparison.Ordinal),
            bool flag => string.Equals(
                flag ? "TRUE" : "FALSE",
                expected,
                StringComparison.Ordinal),
            _ => string.Equals(
                Convert.ToString(cell, CultureInfo.InvariantCulture),
                expected,
                StringComparison.Ordinal),
        };

    /// <summary>
    /// Determines whether a cell holds the expected finite double: Excel
    /// doubles compare exactly; other values degrade through invariant
    /// parsing.
    /// </summary>
    /// <param name="cell">The cell value.</param>
    /// <param name="expected">The expected value.</param>
    /// <returns><see langword="true"/> when the cell matches.</returns>
    private static bool CellMatchesDouble(object? cell, double expected) =>
        cell is double number
            ? !double.IsNaN(number) && !double.IsInfinity(number) && number == expected
            : TryCellDouble(cell, out double parsed) && parsed == expected;

    /// <summary>
    /// Parses a cell as a finite double.
    /// </summary>
    /// <param name="cell">The cell value.</param>
    /// <param name="value">The parsed value.</param>
    /// <returns><see langword="true"/> when the cell holds a finite double.</returns>
    private static bool TryCellDouble(object? cell, out double value) =>
        cell switch
        {
            double number when !double.IsNaN(number) && !double.IsInfinity(number) => True(number, out value),
            string text when double.TryParse(
                text,
                NumberStyles.Float,
                CultureInfo.InvariantCulture,
                out double parsed)
                && !double.IsNaN(parsed)
                && !double.IsInfinity(parsed) => True(parsed, out value),
            _ => FalseDouble(out value),
        };

    private static bool True(double parsed, out double value)
    {
        value = parsed;
        return true;
    }

    private static bool FalseDouble(out double value)
    {
        value = 0;
        return false;
    }

    /// <summary>
    /// Parses a cell as a finite double, degrading an unparseable or non-finite
    /// value to zero. Safe for projection only because every numeric style column
    /// was validated before this runs (R2.7c).
    /// </summary>
    /// <param name="value">The cell value.</param>
    /// <returns>The finite double, or zero.</returns>
    private static double ToDouble(object? value) =>
        TryCellDouble(value, out double parsed) ? parsed : 0;

    /// <summary>
    /// Converts cell text: <see langword="null"/> and NaN/infinity become
    /// empty; everything else is invariant text.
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
    /// Returns a worksheet's list objects. Test seam over the COM property.
    /// </summary>
    /// <param name="worksheet">The configuration worksheet.</param>
    /// <returns>The list objects.</returns>
    internal virtual ListObjects GetListObjects(Worksheet worksheet) => worksheet.ListObjects;

    /// <summary>
    /// Returns the sheet at the one-based index. Test seam over the COM
    /// parameterised <c>Sheets.Item</c> property.
    /// </summary>
    /// <param name="sheets">The workbook's sheets.</param>
    /// <param name="index">The one-based sheet index.</param>
    /// <returns>The sheet at the index.</returns>
    internal virtual object GetSheetAt(Sheets sheets, int index) => sheets[index];

    /// <summary>
    /// Returns the list object at the one-based index. Test seam over the
    /// COM parameterised <c>ListObjects.Item</c> property.
    /// </summary>
    /// <param name="listObjects">The worksheet's list objects.</param>
    /// <param name="index">The one-based table index.</param>
    /// <returns>The list object at the index.</returns>
    internal virtual ListObject GetTableAt(ListObjects listObjects, int index) => listObjects[index];

    /// <summary>
    /// Returns the list column at the one-based index. Test seam over the
    /// COM parameterised <c>ListColumns.Item</c> property.
    /// </summary>
    /// <param name="columns">The table's list columns.</param>
    /// <param name="index">The one-based column index.</param>
    /// <returns>The list column at the index.</returns>
    internal virtual ListColumn GetColumnAt(ListColumns columns, int index) => columns[index];

    /// <summary>
    /// Returns a table's body range. Test seam over the COM property.
    /// </summary>
    /// <param name="table">The table.</param>
    /// <returns>The body range, or <see langword="null"/> when empty.</returns>
    internal virtual Excel.Range? GetTableBody(ListObject table) => table.DataBodyRange;

    /// <summary>
    /// Returns the bulk <c>Value2</c> payload of a range. Test seam so
    /// contract tests inject <c>object[,]</c> without COM.
    /// </summary>
    /// <param name="body">The range.</param>
    /// <returns>The <c>Value2</c> payload.</returns>
    internal virtual object? GetBodyValues(Excel.Range body) => body.Value2;
}
