using System.Globalization;
using GanttCreator.Core;

namespace GanttCreator.Office;

public partial class ExcelConfigCatalogueReader
{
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
}
