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
public class ExcelConfigCatalogueReader(object? application, Action<string>? trace = null) : IConfigCatalogueReader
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
    /// Validates the <c>tblGanttTypes</c> rows against the projected
    /// <see cref="EntityTypeCatalog"/> rows (ADR-0007 D2/D7).
    /// </summary>
    /// <param name="rows">The body rows.</param>
    /// <returns>The first mismatch, or <see langword="null"/> when valid.</returns>
    private static ConfigReadRefusalReason? ValidateTypes(List<object?[]> rows)
    {
        if (rows.Count != GanttCatalogues.TypeRows.Count)
        {
            return ConfigReadRefusalReason.RowCountMismatch;
        }

        for (int index = 0; index < rows.Count; index++)
        {
            GanttTypeCatalogueRow expected = GanttCatalogues.TypeRows[index];
            string[] expectedCells =
            [
                expected.TypeName,
                expected.DisplayName,
                expected.Kind,
                expected.DateMode,
                expected.DefaultStyleKey,
                expected.ColourCapability,
                expected.RequiresStyleKey,
                expected.AllowedLabelPositions,
            ];
            if (!RowMatches(rows[index], expectedCells))
            {
                return ConfigReadRefusalReason.CatalogueMismatch;
            }
        }

        return null;
    }

    /// <summary>
    /// Validates the <c>tblGanttStyles</c> built-in rows against the
    /// resolved Core presets (ADR-0007 D7). Additional user rows after the
    /// built-ins are permitted (ADR-0007 D4).
    /// </summary>
    /// <param name="rows">The body rows.</param>
    /// <param name="styles">The projected style registry on success.</param>
    /// <returns>The first mismatch, or <see langword="null"/> when valid.</returns>
    private static ConfigReadRefusalReason? ValidateStyles(
        List<object?[]> rows,
        out GanttStyleRegistry? styles)
    {
        styles = null;
        if (rows.Count < GanttCatalogues.StylePresets.Count)
        {
            return ConfigReadRefusalReason.RowCountMismatch;
        }

        for (int index = 0; index < GanttCatalogues.StylePresets.Count; index++)
        {
            GanttStylePreset preset = GanttCatalogues.StylePresets[index];
            if (rows[index].Length < GanttCatalogues.StylesHeaders.Length)
            {
                return ConfigReadRefusalReason.RowCountMismatch;
            }

            // Colour format first. A malformed colour is the more specific
            // finding, and with exact-match first BadColourFormat would be
            // unreachable for every style row (a malformed colour can never
            // equal a valid catalogue colour). Empty is permitted: the
            // stroke and fill tokens are optional for several presets.
            foreach (int colourColumn in new[] { 2, 3, 7, 15 })
            {
                string colourText = ToText(rows[index][colourColumn]);
                if (colourText.Length > 0 && !GanttColourToken.IsValidHex(colourText))
                {
                    return ConfigReadRefusalReason.BadColourFormat;
                }
            }

            // Columns 2 (FillColour) and 3 (StrokeColour) are editable colour
            // cells: `WriteTheme` writes user-edited colours there, so they
            // must not be compared against the preset's original values.
            // They are already validated for colour format above (columns 2,
            // 3, 7 are checked for valid hex). Only text cells that cannot
            // be edited — StyleKey (col 0), DisplayName (col 1), HatchPattern
            // (col 4) — are compared exactly against the preset.
            //
            // Column 14 (StrokeDash) is projected rather than exact-matched
            // for the one built-in style whose dash the user may change: the
            // delineator's line type, so `WriteTheme` writes the chosen dash
            // there. Every other built-in style's dash is code-owned and is
            // still compared exactly against the preset. A row carrying a
            // dash the reader cannot parse is a refusal, not a silent
            // fallback to the preset.
            (int column, string expected)[] textCells =
            [
                (0, preset.StyleKey),
                (1, preset.DisplayName),
                (4, preset.HatchPattern.ToString()),
            ];
            foreach ((int column, string expected) in textCells)
            {
                if (!CellMatches(rows[index][column], expected))
                {
                    return ConfigReadRefusalReason.CatalogueMismatch;
                }
            }

            GanttStrokeDash rowDash = preset.StrokeDash;
            if (GanttStyleDashPolicy.IsUserEditable(preset.StyleKey))
            {
                if (!Enum.TryParse(
                    ToText(rows[index][14]),
                    ignoreCase: false,
                    out GanttStrokeDash parsedDash)
                    || !Enum.IsDefined(parsedDash))
                {
                    return ConfigReadRefusalReason.CatalogueMismatch;
                }

                rowDash = parsedDash;
            }
            else if (!CellMatches(rows[index][14], preset.StrokeDash.ToString()))
            {
                return ConfigReadRefusalReason.CatalogueMismatch;
            }

            double[] expectedNumbers =
            [
                preset.HatchPitchPt,
                preset.HatchLinePt,
                preset.StandardOutlinePt,
                preset.ActivityHeightPt,
                preset.MilestoneSizePt,
            ];

            // The numeric columns are not contiguous: TextColour (7) sits
            // between HatchLinePt (6) and StandardOutlinePt (8), and
            // MilestoneSizePt (10) closes the original row. See StylesHeaders.
            int[] numberColumns = [5, 6, 8, 9, 10];
            for (int column = 0; column < expectedNumbers.Length; column++)
            {
                if (!CellMatchesDouble(rows[index][numberColumns[column]], expectedNumbers[column]))
                {
                    return ConfigReadRefusalReason.CatalogueMismatch;
                }
            }

            string[] capabilityCells =
            [
                preset.DefaultLabelPosition.ToString(),
                string.Join(
                    " ",
                    preset.AllowedLabelPositions
                        .Select(position => position.ToString())
                        .OrderBy(name => name, StringComparer.Ordinal)),
                preset.ColourCapability.ToString(),
            ];
            for (int column = 0; column < capabilityCells.Length; column++)
            {
                if (!CellMatches(rows[index][11 + column], capabilityCells[column]))
                {
                    return ConfigReadRefusalReason.CatalogueMismatch;
                }
            }
        }

        HashSet<string> seenStyleKeys = GanttCatalogues.StylePresets
            .Select(preset => preset.StyleKey)
            .ToHashSet(StringComparer.Ordinal);
        for (int index = GanttCatalogues.StylePresets.Count; index < rows.Count; index++)
        {
            if (ValidateUserStyleCapabilities(rows[index]) is { } userStyleRefusal)
            {
                return userStyleRefusal;
            }

            string styleKey = ToText(rows[index][0]);
            if (styleKey.Length == 0 || !seenStyleKeys.Add(styleKey))
            {
                return ConfigReadRefusalReason.ValueOutOfRange;
            }
        }

        List<GanttStyleDefinition> definitions = [];
        for (int index = 0; index < GanttCatalogues.StylePresets.Count; index++)
        {
            GanttStylePreset preset = GanttCatalogues.StylePresets[index];
            // Columns 2 (FillColour), 3 (StrokeColour), and 7 (TextColour) are
            // editable colour cells: WriteTheme writes user-edited colours
            // there, so Read() must project them from the row rather than from
            // the code-owned preset defaults. Column 14 (StrokeDash) is
            // projected for the one style whose dash the user may change: the
            // delineator's line type. Columns 0, 1, 4, 11, 12, 13 are
            // exact-matched against the preset above, so using preset.* for
            // those is safe.
            GanttStrokeDash rowDash = preset.StrokeDash;
            if (GanttStyleDashPolicy.IsUserEditable(preset.StyleKey)
                && Enum.TryParse(
                    ToText(rows[index][14]),
                    ignoreCase: false,
                    out GanttStrokeDash parsedDash)
                && Enum.IsDefined(parsedDash))
            {
                rowDash = parsedDash;
            }

            definitions.Add(new GanttStyleDefinition(
                preset.StyleKey,
                preset.AllowedLabelPositions,
                preset.ColourCapability,
                preset.DefaultLabelPosition,
                ToText(rows[index][2]),
                ToText(rows[index][3]),
                ToText(rows[index][7]),
                preset.HatchPattern,
                preset.HatchPitchPt,
                preset.HatchLinePt,
                preset.StandardOutlinePt,
                preset.ActivityHeightPt,
                preset.MilestoneSizePt,
                DisplayName: null,
                StrokeDash: rowDash,
                HatchBackgroundColour: ToText(rows[index][15])));
        }

        for (int index = GanttCatalogues.StylePresets.Count; index < rows.Count; index++)
        {
            object?[] row = rows[index];
            HashSet<GanttLabelPosition> allowed = [.. ToText(row[12])
                .Split(' ', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries)
                .Select(text => Enum.Parse<GanttLabelPosition>(text, ignoreCase: false))];
            EntityColourCapability colour = Enum.Parse<EntityColourCapability>(ToText(row[13]), ignoreCase: false);
            // R2.7c: project the resolved columns the user row already validated.
            // Without this a user-authored style has capabilities but no formatting,
            // so the resolver cannot render it (R5.6a's Refresh gate).
            definitions.Add(new GanttStyleDefinition(
                ToText(row[0]),
                allowed,
                colour,
                Enum.Parse<GanttLabelPosition>(ToText(row[11]), ignoreCase: false),
                ToText(row[2]),
                ToText(row[3]),
                ToText(row[7]),
                Enum.Parse<GanttHatchPattern>(ToText(row[4]), ignoreCase: false),
                ToDouble(row[5]),
                ToDouble(row[6]),
                ToDouble(row[8]),
                ToDouble(row[9]),
                ToDouble(row[10]),
                ToText(row[1]),
                Enum.Parse<GanttStrokeDash>(ToText(row[14]), ignoreCase: false),
                ToText(row[15])));
        }

        styles = new GanttStyleRegistry(definitions);
        return null;
    }

    private static ConfigReadRefusalReason? ValidateUserStyleCapabilities(object?[] row)
    {
        if (row.Length < GanttCatalogues.StylesHeaders.Length)
        {
            return ConfigReadRefusalReason.RowCountMismatch;
        }

        string defaultText = ToText(row[11]);
        if (!Enum.TryParse(defaultText, ignoreCase: false, out GanttLabelPosition defaultPosition)
            || !Enum.IsDefined(defaultPosition))
        {
            return ConfigReadRefusalReason.ValueOutOfRange;
        }

        string[] allowedTexts = ToText(row[12])
            .Split(' ', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries);
        if (allowedTexts.Length == 0)
        {
            return ConfigReadRefusalReason.ValueOutOfRange;
        }

        HashSet<GanttLabelPosition> allowed = [];
        foreach (string allowedText in allowedTexts)
        {
            if (!Enum.TryParse(allowedText, ignoreCase: false, out GanttLabelPosition position)
                || !Enum.IsDefined(position)
                || !allowed.Add(position))
            {
                return ConfigReadRefusalReason.ValueOutOfRange;
            }
        }

        // R2.7c: the resolved columns are validated here, not only projected later.
        // Without this a user row carrying a negative metric or a lowercase colour
        // would be projected as 0/empty and render as a silent blank style.
        return !TryReadUserStyleMetrics(row, out double[]? metrics)
            || metrics.Any(value => value < 0)
            || !IsOptionalUppercaseColour(ToText(row[2]))
            || !IsOptionalUppercaseColour(ToText(row[3]))
            || !IsOptionalUppercaseColour(ToText(row[7]))
            || !Enum.TryParse(ToText(row[4]), ignoreCase: false, out GanttHatchPattern hatchPattern)
            || !Enum.IsDefined(hatchPattern)
            || !Enum.TryParse(ToText(row[14]), ignoreCase: false, out GanttStrokeDash strokeDash)
            || !Enum.IsDefined(strokeDash)
            || !allowed.Contains(defaultPosition)
            || !Enum.TryParse(ToText(row[13]), ignoreCase: false, out EntityColourCapability colourCapability)
            || !IsKnownColourCapability(colourCapability)
            ? ConfigReadRefusalReason.ValueOutOfRange
            : null;
    }

    /// <summary>
    /// Reads the five numeric style columns of a user row in contract order:
    /// HatchPitchPt, HatchLinePt, StandardOutlinePt, ActivityHeightPt, and
    /// MilestoneSizePt.
    /// </summary>
    /// <param name="row">The user style row.</param>
    /// <param name="metrics">The five finite metric values.</param>
    /// <returns><see langword="true"/> when every column is a finite number.</returns>
    private static bool TryReadUserStyleMetrics(object?[] row, out double[] metrics)
    {
        int[] columns = [5, 6, 8, 9, 10];
        metrics = new double[columns.Length];
        for (int index = 0; index < columns.Length; index++)
        {
            if (!TryCellDouble(row[columns[index]], out metrics[index]))
            {
                metrics = [];
                return false;
            }
        }

        return true;
    }

    /// <summary>
    /// Returns whether a resolved style colour is empty or uppercase
    /// <c>#RRGGBB</c>, matching <c>GanttStyleDefinition.ValidateFormatting</c>
    /// and the built-in preset contract. <see cref="GanttColourToken.IsValidHex"/>
    /// is the shared rule: <c>ColourHex.TryParse</c> would additionally accept a
    /// <c>#RRGGBBAA</c> form and surrounding whitespace, which the registry then
    /// rejects at construction, turning a typed refusal into a thrown exception.
    /// </summary>
    /// <param name="text">The cell text.</param>
    /// <returns><see langword="true"/> when the colour is empty or well-formed.</returns>
    private static bool IsOptionalUppercaseColour(string text) =>
        text.Length == 0 || GanttColourToken.IsValidHex(text);

    private static bool IsKnownColourCapability(EntityColourCapability capability)
    {
        const EntityColourCapability known =
            EntityColourCapability.Fill | EntityColourCapability.Stroke |
            EntityColourCapability.Hatch | EntityColourCapability.StyleDefined;
        return (capability & ~known) == EntityColourCapability.None;
    }

    /// <summary>
    /// Validates the <c>tblGanttMetrics</c> rows against the code-owned
    /// tokens: exact names and defaults, every value finite and inside its
    /// valid range (ADR-0007 D2).
    /// </summary>
    /// <param name="rows">The body rows.</param>
    /// <returns>The first mismatch, or <see langword="null"/> when valid.</returns>
    private static ConfigReadRefusalReason? ValidateMetrics(List<object?[]> rows)
    {
        if (rows.Count != GanttCatalogues.Metrics.Count)
        {
            return ConfigReadRefusalReason.RowCountMismatch;
        }

        for (int index = 0; index < rows.Count; index++)
        {
            GanttMetricToken metric = GanttCatalogues.Metrics[index];
            object?[] row = rows[index];
            if (row.Length < GanttCatalogues.MetricsHeaders.Length)
            {
                return ConfigReadRefusalReason.RowCountMismatch;
            }

            if (!CellMatches(row[0], metric.Name))
            {
                return ConfigReadRefusalReason.CatalogueMismatch;
            }

            if (!TryCellDouble(row[1], out double @default)
                || !TryCellDouble(row[2], out double minimum)
                || !TryCellDouble(row[3], out double maximum))
            {
                return ConfigReadRefusalReason.ValueOutOfRange;
            }

            // Internal consistency first (a tampered range is a range
            // refusal, not a drift finding). The DefaultValue column is
            // editable by theme edits (R5.6) — only Minimum and Maximum must
            // match the code-owned token exactly.
            if (minimum > maximum || @default < minimum || @default > maximum)
            {
                return ConfigReadRefusalReason.ValueOutOfRange;
            }

            if (minimum != metric.Minimum
                || maximum != metric.Maximum)
            {
                return ConfigReadRefusalReason.CatalogueMismatch;
            }
        }

        return null;
    }

    /// <summary>
    /// Validates the <c>tblGanttSettings</c> rows: the key set must be the
    /// approved keys (ADR-0007 D3) and every boolean-typed value must be
    /// <c>TRUE</c>/<c>FALSE</c>. Returns the effective map.
    /// </summary>
    /// <param name="rows">The body rows.</param>
    /// <param name="settings">The effective key/value map on success.</param>
    /// <returns>The first mismatch, or <see langword="null"/> when valid.</returns>
    private static ConfigReadRefusalReason? ValidateSettings(
        List<object?[]> rows,
        out Dictionary<string, string>? settings)
    {
        settings = null;
        if (rows.Count != GanttCatalogues.Settings.Count)
        {
            return ConfigReadRefusalReason.RowCountMismatch;
        }

        Dictionary<string, string> map = new(StringComparer.Ordinal);
        for (int index = 0; index < rows.Count; index++)
        {
            object?[] row = rows[index];
            if (row.Length < GanttCatalogues.SettingsHeaders.Length)
            {
                return ConfigReadRefusalReason.RowCountMismatch;
            }

            GanttSettingDefinition expected = GanttCatalogues.Settings[index];
            if (!CellMatches(row[0], expected.Key))
            {
                return ConfigReadRefusalReason.CatalogueMismatch;
            }

            string value = ToText(row[1]);
            if (ValidateSettingValue(expected, value) is { } valueRefusal)
            {
                return valueRefusal;
            }

            map[expected.Key] = value;
        }

        if (!GanttChartSettings.TryParseTimeScale(map["TimeScale"], out GanttTimeScale scale)
            || !GanttChartSettings.TryParsePeriodLabelFormat(map["PeriodLabelFormat"], out GanttPeriodLabelFormat format)
            || !GanttChartSettings.IsCompatible(scale, format))
        {
            return ConfigReadRefusalReason.ValueOutOfRange;
        }

        // R5.25. The mode is one closed token and the two calendar keys are read as a
        // pair: a bad day token, a bad ISO date, a duplicate, an unsorted list, an empty
        // working week, or an over-cap holiday list is refused rather than defaulted.
        // Silently falling back to Monday–Friday would change every duration in the
        // workbook while the configuration still looked healthy.
        if (!GanttDurationModes.TryParse(map[GanttDurationModes.SettingKey], out _)
            || !WorkingCalendarSettings.Parse(
                map[WorkingCalendarSettings.WorkingDaysKey],
                map[WorkingCalendarSettings.WorkingHolidaysKey]).Succeeded)
        {
            return ConfigReadRefusalReason.ValueOutOfRange;
        }

        settings = map;
        return null;
    }

    /// <summary>
    /// Validates one setting value against the rule its key carries.
    /// </summary>
    /// <param name="expected">The approved setting definition.</param>
    /// <param name="value">The stored value text.</param>
    /// <returns>The first mismatch, or <see langword="null"/> when valid.</returns>
    /// <remarks>
    /// Shared by <c>tblGanttSettings</c> and <c>tblGanttChartSettings</c>, so a chart
    /// override is accepted under exactly the contract the global value is accepted under.
    /// </remarks>
    private static ConfigReadRefusalReason? ValidateSettingValue(
        GanttSettingDefinition expected,
        string value)
    {
        if (IsBooleanSetting(expected.Key) && value != "TRUE" && value != "FALSE")
        {
            return ConfigReadRefusalReason.ValueOutOfRange;
        }

        // A chart-chrome colour must be an uppercase #RRGGBB. A malformed one is refused
        // rather than substituted, so the chart never silently renders a colour the
        // workbook did not ask for: the entity guide's rule is that a colour is never
        // replaced behind the user's back.
        if (GanttChartChrome.IsColourSettingKey(expected.Key)
            && !GanttColourToken.IsValidHex(value))
        {
            return ConfigReadRefusalReason.BadColourFormat;
        }

        if (expected.Key == "ChartTitle" && string.IsNullOrWhiteSpace(value))
        {
            return ConfigReadRefusalReason.ValueOutOfRange;
        }

        if (expected.Key == "TimeScale" && !GanttChartSettings.TryParseTimeScale(value, out _))
        {
            return ConfigReadRefusalReason.ValueOutOfRange;
        }

        if (expected.Key == "PeriodLabelFormat" && !GanttChartSettings.TryParsePeriodLabelFormat(value, out _))
        {
            return ConfigReadRefusalReason.ValueOutOfRange;
        }

        if ((expected.Key == "PlotStartMode" || expected.Key == "PlotFinishMode")
            && !PlotRangeModes.TryParse(value, out _))
        {
            return ConfigReadRefusalReason.ValueOutOfRange;
        }

        if (expected.Key == "Margin" && !GanttPlotMargins.TryParse(value, out _))
        {
            return ConfigReadRefusalReason.ValueOutOfRange;
        }

        if (expected.Key == "MarginCm"
            && (!double.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture, out double marginCm)
                || !double.IsFinite(marginCm)
                || marginCm < GanttPlotMargins.MinimumCustomCm
                || marginCm > GanttPlotMargins.MaximumCustomCm))
        {
            return ConfigReadRefusalReason.ValueOutOfRange;
        }

        // R8.8: the PNG-export target is a closed two-value set. A bad value is refused,
        // never defaulted behind the user's back, so the export never silently changes
        // where the image goes.
        if (expected.Key == GanttPngExport.TargetSettingKey
            && !GanttPngExport.TryParse(value, out _))
        {
            return ConfigReadRefusalReason.ValueOutOfRange;
        }

        // R5.25: the duration mode is likewise a closed token, and a chart override of
        // it is a normal case because every other ribbon setting is chart-scoped.
        return expected.Key == GanttDurationModes.SettingKey
            && !GanttDurationModes.TryParse(value, out _)
            ? ConfigReadRefusalReason.ValueOutOfRange
            : null;
    }

    /// <summary>
    /// Validates the <c>tblGanttChartSettings</c> rows: each row names a non-default chart,
    /// an approved setting key, and a value that passes that key's own rule.
    /// </summary>
    /// <param name="rows">The body rows; empty when the optional table is absent.</param>
    /// <param name="chartSettings">The overrides keyed by chart on success.</param>
    /// <returns>The first mismatch, or <see langword="null"/> when valid.</returns>
    /// <remarks>
    /// The table is per-workbook data, not catalogue data, so it has no fixed row count and
    /// no hash coverage. A duplicate <c>(ChartId, SettingKey)</c> pair is refused rather
    /// than resolved by "last row wins": two stored answers for one key is damage, and
    /// guessing which one the user meant would hide it.
    /// </remarks>
    private static ConfigReadRefusalReason? ValidateChartSettings(
        List<object?[]> rows,
        out Dictionary<GanttChartId, IReadOnlyDictionary<string, string>>? chartSettings)
    {
        chartSettings = null;
        Dictionary<string, GanttSettingDefinition> approved = new(StringComparer.Ordinal);
        foreach (GanttSettingDefinition setting in GanttCatalogues.Settings)
        {
            approved[setting.Key] = setting;
        }

        Dictionary<GanttChartId, Dictionary<string, string>> map = [];
        foreach (object?[] row in rows)
        {
            if (row.Length < GanttCatalogues.ChartSettingsHeaders.Length)
            {
                return ConfigReadRefusalReason.RowCountMismatch;
            }

            string chartText = ToText(row[0]);
            if (!GanttChartId.TryParse(chartText, out GanttChartId? chartId)
                || chartId is null
                || chartId.IsDefault)
            {
                return ConfigReadRefusalReason.CatalogueMismatch;
            }

            string key = ToText(row[1]);
            if (!approved.TryGetValue(key, out GanttSettingDefinition? definition))
            {
                return ConfigReadRefusalReason.CatalogueMismatch;
            }

            // R5.25: one calendar is shared by every chart sheet, so the working week
            // and the holiday list may never be overridden per chart.
            if (WorkingCalendarSettings.IsGlobalOnlyKey(key))
            {
                return ConfigReadRefusalReason.CatalogueMismatch;
            }

            string value = ToText(row[2]);
            if (ValidateSettingValue(definition, value) is { } valueRefusal)
            {
                return valueRefusal;
            }

            if (!map.TryGetValue(chartId, out Dictionary<string, string>? chartMap))
            {
                chartMap = new Dictionary<string, string>(StringComparer.Ordinal);
                map[chartId] = chartMap;
            }

            if (!chartMap.TryAdd(key, value))
            {
                return ConfigReadRefusalReason.CatalogueMismatch;
            }
        }

        Dictionary<GanttChartId, IReadOnlyDictionary<string, string>> result = [];
        foreach (KeyValuePair<GanttChartId, Dictionary<string, string>> pair in map)
        {
            result[pair.Key] = pair.Value;
        }

        chartSettings = result;
        return null;
    }

    /// <summary>
    /// Validates the <c>tblGanttConfig</c> metadata rows: the schema version
    /// must match <see cref="GanttSchemaVersion.CurrentSchemaVersion"/>, the
    /// stored hash must match the code-owned catalogue hash (ADR-0007 D6),
    /// and the workbook ID must be present. Returns the workbook ID.
    /// </summary>
    /// <param name="rows">The body rows.</param>
    /// <param name="workbookId">The workbook ID on success.</param>
    /// <returns>The first mismatch, or <see langword="null"/> when valid.</returns>
    private static ConfigReadRefusalReason? ValidateConfig(
        List<object?[]> rows,
        out string? workbookId)
    {
        workbookId = null;
        if (rows.Count != _configRowCount)
        {
            return ConfigReadRefusalReason.RowCountMismatch;
        }

        HashSet<string> approvedConfigKeys = new HashSet<string>(StringComparer.Ordinal)
        {
            GanttCatalogues.ConfigSchemaVersionKey,
            GanttCatalogues.ConfigCatalogueHashKey,
            GanttCatalogues.ConfigWorkbookIdKey,
            GanttCatalogues.ConfigAddInVersionKey,
        };
        Dictionary<string, string> map = new(StringComparer.Ordinal);
        foreach (object?[] row in rows)
        {
            if (row.Length < GanttCatalogues.ConfigHeaders.Length)
            {
                return ConfigReadRefusalReason.RowCountMismatch;
            }

            string key = ToText(row[0]);
            if (key.Length == 0
                || !approvedConfigKeys.Contains(key)
                || !map.TryAdd(key, ToText(row[1])))
            {
                return ConfigReadRefusalReason.CatalogueMismatch;
            }
        }

        return map.Count == approvedConfigKeys.Count
            ? !map.TryGetValue(GanttCatalogues.ConfigSchemaVersionKey, out string? schemaText)
                || schemaText != GanttSchemaVersion.CurrentSchemaVersion.ToString(CultureInfo.InvariantCulture)
                ? ConfigReadRefusalReason.CatalogueHashMismatch
                : ValidateStoredHash(map, ref workbookId)
            : ConfigReadRefusalReason.CatalogueMismatch;
    }

    /// <summary>
    /// Validates the stored catalogue hash against the code-owned catalogue
    /// hash (ADR-0007 D6).
    /// </summary>
    /// <param name="map">The parsed config rows.</param>
    /// <param name="workbookId">The assigned workbook ID.</param>
    /// <returns>The mismatch reason, or the workbook-ID validation outcome.</returns>
    private static ConfigReadRefusalReason? ValidateStoredHash(
        Dictionary<string, string> map,
        ref string? workbookId)
    {
        if (!map.TryGetValue(GanttCatalogues.ConfigCatalogueHashKey, out string? hash)
            || !string.Equals(hash, GanttCatalogues.ComputeCatalogueHash(), StringComparison.OrdinalIgnoreCase))
        {
            return ConfigReadRefusalReason.CatalogueHashMismatch;
        }

        if (!map.TryGetValue(GanttCatalogues.ConfigWorkbookIdKey, out workbookId)
            || string.IsNullOrWhiteSpace(workbookId))
        {
            workbookId = null;
            return ConfigReadRefusalReason.CatalogueMismatch;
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
