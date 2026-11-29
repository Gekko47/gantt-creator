namespace GanttCreator.Core;

/// <summary>
/// Resolves the effective settings map for one chart: the chart's overrides over the
/// workbook's global settings (ADR-0078 D7).
/// </summary>
/// <remarks>
/// <para>
/// <b>One resolution rule.</b> A key present in the chart's override map wins; every other
/// key falls back to the global <c>tblGanttSettings</c> value. The default chart never has
/// overrides — its writes go to the global rows — so it resolves to the globals whatever the
/// override map holds. An absent chart, a default chart, or a chart with no rows all resolve
/// to the same globals, which keeps a version-31 workbook byte-identical.
/// </para>
/// <para>
/// The returned map is the caller's to read only. When no override applies the global
/// instance is returned unchanged rather than copied, so the hot refresh path allocates
/// nothing for the one-chart workbook.
/// </para>
/// </remarks>
public static class GanttChartSettingsOverlay
{
    /// <summary>
    /// Resolves the effective settings for <paramref name="chartId"/>.
    /// </summary>
    /// <param name="global">The validated global settings map.</param>
    /// <param name="chartSettings">
    /// The per-chart overrides, keyed by chart identity, or an empty map when the workbook
    /// has no override table.
    /// </param>
    /// <param name="chartId">
    /// The chart whose settings are wanted, or <see langword="null"/> when the caller has no
    /// resolved chart.
    /// </param>
    /// <returns>
    /// The chart's map when it has overrides, otherwise the global map.
    /// </returns>
    /// <exception cref="ArgumentNullException">
    /// Thrown when <paramref name="global"/> or <paramref name="chartSettings"/> is null.
    /// </exception>
    public static IReadOnlyDictionary<string, string> Resolve(
        IReadOnlyDictionary<string, string> global,
        IReadOnlyDictionary<GanttChartId, IReadOnlyDictionary<string, string>> chartSettings,
        GanttChartId? chartId)
    {
        ArgumentNullException.ThrowIfNull(global);
        ArgumentNullException.ThrowIfNull(chartSettings);

        if (chartId is null
            || chartId.IsDefault
            || !chartSettings.TryGetValue(chartId, out IReadOnlyDictionary<string, string>? overrides)
            || overrides.Count == 0)
        {
            return global;
        }

        Dictionary<string, string> merged = new(global, StringComparer.Ordinal);
        foreach (KeyValuePair<string, string> pair in overrides)
        {
            merged[pair.Key] = pair.Value;
        }

        return merged;
    }
}
