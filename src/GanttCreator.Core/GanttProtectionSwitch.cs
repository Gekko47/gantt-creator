namespace GanttCreator.Core;

/// <summary>
/// The <c>ProtectGanttSheet</c> setting: the workbook's switch that asks the add-in to apply its
/// own worksheet protection (schema version 22, ADR-0055).
/// </summary>
/// <remarks>
/// <para>
/// <b>One key, one parse authority.</b> The refresh orchestrator and the open-time reconcile both
/// have to answer "does this workbook want the add-in's protection?", and a second private parse
/// would be a second answer. This type is the only place the stored text is read, exactly as
/// <see cref="GanttAutoRefresh"/> is the only reader of its own switch.
/// </para>
/// <para>
/// <b>Absent and unreadable both mean ON.</b> The catalogue's default is
/// <see cref="EnabledValue"/>; a workbook written before the key existed, or a hidden cell carrying
/// a typo, keeps the behaviour every release has shipped. Only an explicit
/// <see cref="DisabledValue"/> opts out. Reading an unreadable value as "off" would silently stop
/// the protection on a workbook nobody switched off.
/// </para>
/// <para>
/// <b>The switch is not proof of ownership.</b> It records the user's request; the add-in still
/// claims ownership only after a successful release and re-protect (R5.26 D1/D6). A sheet protected
/// with a password the add-in does not have is never adopted whatever this value says.
/// </para>
/// </remarks>
public static class GanttProtectionSwitch
{
    /// <summary>The settings key that stores the protection switch (schema version 22).</summary>
    public const string SettingKey = "ProtectGanttSheet";

    /// <summary>The stored value meaning the add-in applies its own protection.</summary>
    public const string EnabledValue = "TRUE";

    /// <summary>The stored value meaning the sheet is left as the user saved it.</summary>
    public const string DisabledValue = "FALSE";

    /// <summary>Returns the stored text for a switch state.</summary>
    /// <param name="protects">Whether the add-in applies its own protection.</param>
    /// <returns>The single stored form, so two workbooks' text differs only when the choice does.</returns>
    public static string Format(bool protects) => protects ? EnabledValue : DisabledValue;

    /// <summary>Reads the stored switch.</summary>
    /// <param name="stored">The stored cell text, or null/blank when the key is absent.</param>
    /// <returns>
    /// <see langword="true"/> unless the value is explicitly <see cref="DisabledValue"/>, compared
    /// trimmed and case-insensitively.
    /// </returns>
    /// <remarks>
    /// Deliberately fail-open: a workbook that never wrote the key, and a value that is not the
    /// disabled token, both keep the behaviour every release has shipped.
    /// </remarks>
    public static bool Parse(string? stored) =>
        !string.Equals(stored?.Trim(), DisabledValue, StringComparison.OrdinalIgnoreCase);

    /// <summary>Reads the switch from an effective settings map.</summary>
    /// <param name="settings">The chart's effective settings for the pass.</param>
    /// <returns><see langword="true"/> unless the map carries an explicit <c>FALSE</c>.</returns>
    /// <exception cref="ArgumentNullException"><paramref name="settings"/> is <see langword="null"/>.</exception>
    public static bool Protects(IReadOnlyDictionary<string, string> settings)
    {
        ArgumentNullException.ThrowIfNull(settings);

        return Parse(settings.TryGetValue(SettingKey, out string? stored) ? stored : null);
    }
}
