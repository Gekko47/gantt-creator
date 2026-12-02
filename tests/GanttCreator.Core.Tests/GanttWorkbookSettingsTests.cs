namespace GanttCreator.Core.Tests;

/// <summary>
/// The workbook-global preference classification (ADR-0078 D5, owner default 2026-11-28): the
/// automatic-refresh switch and the PNG export preferences are user choices, so they never become
/// a duplicated chart's override.
/// </summary>
public class GanttWorkbookSettingsTests
{
    [Theory]
    [InlineData(GanttAutoRefresh.SettingKey)]
    [InlineData(GanttPngExport.TargetSettingKey)]
    [InlineData(GanttPngExport.FolderSettingKey)]
    [InlineData(WorkingCalendarSettings.WorkingDaysKey)]
    [InlineData(WorkingCalendarSettings.WorkingHolidaysKey)]
    public void The_user_preferences_are_workbook_global(string key) =>
        Assert.True(GanttWorkbookSettings.IsWorkbookGlobal(key));

    [Theory]
    [InlineData("ChartTitle")]
    [InlineData("TimeScale")]
    [InlineData("PlotStartDate")]
    [InlineData(GanttDurationModes.SettingKey)]
    [InlineData(GanttColumnVisibility.SettingKey)]
    public void Chart_presentation_keys_are_not_workbook_global(string key) =>
        Assert.False(GanttWorkbookSettings.IsWorkbookGlobal(key));

    /// <summary>
    /// A null or unlisted key is chart presentation by default: the write then scopes it to the
    /// chart, which is the conservative answer for a duplicated chart's own settings.
    /// </summary>
    [Fact]
    public void A_null_or_unlisted_key_is_not_workbook_global()
    {
        Assert.False(GanttWorkbookSettings.IsWorkbookGlobal(null));
        Assert.False(GanttWorkbookSettings.IsWorkbookGlobal(string.Empty));
        Assert.False(GanttWorkbookSettings.IsWorkbookGlobal("NotARealSetting"));
    }

    /// <summary>
    /// Every classified key is an approved catalogue row, so the classification cannot name a key
    /// the configuration reader would refuse.
    /// </summary>
    [Fact]
    public void Every_workbook_global_key_is_an_approved_catalogue_setting()
    {
        HashSet<string> approved = [.. GanttCatalogues.Settings.Select(setting => setting.Key)];

        Assert.All(
            GanttWorkbookSettings.WorkbookGlobalKeys,
            key => Assert.Contains(key, approved));
    }
}
