namespace GanttCreator.Core.Tests;

/// <summary>
/// The <c>ProtectGanttSheet</c> switch: one persisted key, read fail-open, one reader (R5.26 D10).
/// </summary>
/// <remarks>
/// The switch must keep its historical fail-open direction. A workbook written before schema 22 has
/// no row, and a hidden cell carrying a typo is not evidence the user switched protection off, so
/// only an explicit trimmed, case-insensitive <c>FALSE</c> may opt out.
/// </remarks>
public sealed class GanttProtectionSwitchTests
{
    /// <summary>
    /// Absent means ON: an empty map, a null value, and a blank cell all protect.
    /// </summary>
    [Fact]
    public void An_absent_key_keeps_protection_on()
    {
        Assert.True(GanttProtectionSwitch.Protects(new Dictionary<string, string>()));
        Assert.True(GanttProtectionSwitch.Parse(null));
        Assert.True(GanttProtectionSwitch.Parse("   "));
    }

    /// <summary>The disabled token is read case-insensitively and with surrounding space trimmed.</summary>
    [Theory]
    [InlineData("FALSE")]
    [InlineData("false")]
    [InlineData(" False ")]
    public void FALSE_opted_out_is_read_case_insensitively_and_trimmed(string stored) =>
        Assert.False(GanttProtectionSwitch.Parse(stored));

    /// <summary>
    /// Any other token keeps protection on, matching the catalogue default and the previous
    /// orchestrator behaviour.
    /// </summary>
    [Theory]
    [InlineData("yes")]
    [InlineData("0")]
    [InlineData("Off")]
    [InlineData("TRUE")]
    public void An_unreadable_value_keeps_protection_on(string stored) =>
        Assert.True(GanttProtectionSwitch.Parse(stored));

    /// <summary>A null map is a programming error, not an opt-out.</summary>
    [Fact]
    public void Protects_rejects_a_null_map() =>
        _ = Assert.Throws<ArgumentNullException>(() => GanttProtectionSwitch.Protects(null!));

    /// <summary>
    /// The key is the catalogue row, not a literal at the call sites: a writer that names its own
    /// string would keep working after a rename while the catalogue hash moved.
    /// </summary>
    [Fact]
    public void The_key_is_the_catalogue_row_with_the_enabled_default()
    {
        GanttSettingDefinition row = Assert.Single(
            GanttCatalogues.Settings,
            setting => string.Equals(setting.Key, GanttProtectionSwitch.SettingKey, StringComparison.Ordinal));

        Assert.Equal(GanttProtectionSwitch.EnabledValue, row.DefaultValue);
        Assert.True(GanttProtectionSwitch.Parse(row.DefaultValue));
    }
}
