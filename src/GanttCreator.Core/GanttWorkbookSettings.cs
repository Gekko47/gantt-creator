namespace GanttCreator.Core;

/// <summary>
/// The settings that belong to the workbook rather than to one chart (ADR-0078 D5, owner default
/// 2026-11-28).
/// </summary>
/// <remarks>
/// <para>
/// A chart-presentation key on a duplicated chart is stored as that chart's override in
/// <c>tblGanttChartSettings</c>, so the first chart's global <c>tblGanttSettings</c> row keeps its
/// value. The keys named here are user preferences instead: the automatic-refresh switch and the
/// PNG export's target and remembered folder apply to how the add-in behaves, not to how a chart
/// looks, so they stay in the global rows whichever chart is active.
/// </para>
/// <para>
/// One classification, used by the ribbon's settings write, so a new preference cannot
/// accidentally become a per-chart override by being written from a duplicated chart.
/// </para>
/// </remarks>
public static class GanttWorkbookSettings
{
    /// <summary>
    /// The setting keys that are workbook-global user preferences.
    /// </summary>
    /// <remarks>
    /// Each key is also an approved <see cref="GanttCatalogues.Settings"/> row; a test pins that,
    /// so this set cannot name a key the catalogue reader would refuse.
    /// </remarks>
    public static IReadOnlySet<string> WorkbookGlobalKeys { get; } = new HashSet<string>(
        StringComparer.Ordinal)
    {
        GanttAutoRefresh.SettingKey,
        GanttPngExport.TargetSettingKey,
        GanttPngExport.FolderSettingKey,

        // R5.25: one working week and one holiday list are shared by every chart
        // sheet, so a duplicated chart can never carry its own copy. The duration
        // display mode is deliberately absent: it is chart presentation, like the
        // time scale it sits beside.
        WorkingCalendarSettings.WorkingDaysKey,
        WorkingCalendarSettings.WorkingHolidaysKey,
    };

    /// <summary>
    /// Whether a setting key is a workbook-global preference rather than chart presentation.
    /// </summary>
    /// <param name="key">The setting key, or <see langword="null"/>.</param>
    /// <returns>
    /// <see langword="true"/> when the key is one of <see cref="WorkbookGlobalKeys"/>;
    /// <see langword="false"/> for chart presentation, an unknown key, or a null key.
    /// </returns>
    public static bool IsWorkbookGlobal(string? key) =>
        key is not null && WorkbookGlobalKeys.Contains(key);
}
