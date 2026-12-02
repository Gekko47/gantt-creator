using System.Globalization;

namespace GanttCreator.Core;

/// <summary>
/// The closed ways the engine-owned <c>Duration</c> value may be displayed (R5.25).
/// </summary>
/// <remarks>
/// The mode changes the displayed value and its unit suffix only. Bar geometry, the time
/// scale and the plot range stay calendar-based, because the entity guide's inclusive
/// calendar-day span is the geometry contract and is never recomputed here.
/// </remarks>
public enum GanttDurationMode
{
    /// <summary>Inclusive calendar days, shown as <c>5 c/d</c>.</summary>
    CalendarDays = 0,

    /// <summary>Working days from the workbook calendar, shown as <c>5 w/d</c>.</summary>
    WorkingDays = 1,
}

/// <summary>
/// Strict parser and the single text formatter for the duration display mode (R5.25).
/// </summary>
/// <remarks>
/// Mirrors <see cref="PlotRangeModes"/>: the stored value is an exact enum name, an
/// unrecognised value is refused rather than coerced, and one formatter owns the
/// <c>{n} c/d</c> / <c>{n} w/d</c> text so the live cell, the validation message and the
/// form preview cannot spell it three ways.
/// </remarks>
public static class GanttDurationModes
{
    /// <summary>The settings key that stores the display mode (schema version 33).</summary>
    public const string SettingKey = "DurationMode";

    /// <summary>The unit suffix shown in calendar-day mode.</summary>
    public const string CalendarSuffix = "c/d";

    /// <summary>The unit suffix shown in working-day mode.</summary>
    public const string WorkingSuffix = "w/d";

    /// <summary>The default mode, so a workbook written before the key existed reads as it did.</summary>
    public const GanttDurationMode Default = GanttDurationMode.CalendarDays;

    /// <summary>Attempts to parse a stored mode using exact ordinal text.</summary>
    /// <param name="text">The stored setting text.</param>
    /// <param name="mode">The parsed mode when successful.</param>
    /// <returns><see langword="true"/> when the text is a known mode.</returns>
    public static bool TryParse(string? text, out GanttDurationMode mode)
    {
        switch (text)
        {
            case nameof(GanttDurationMode.CalendarDays):
                mode = GanttDurationMode.CalendarDays;
                return true;
            case nameof(GanttDurationMode.WorkingDays):
                mode = GanttDurationMode.WorkingDays;
                return true;
            default:
                mode = default;
                return false;
        }
    }

    /// <summary>Formats one day count with the mode's unit suffix.</summary>
    /// <param name="days">The non-negative day count.</param>
    /// <param name="mode">The display mode.</param>
    /// <returns>The stored display text, such as <c>5 c/d</c>.</returns>
    /// <exception cref="ArgumentOutOfRangeException">
    /// Thrown when <paramref name="days"/> is negative or <paramref name="mode"/> is undefined.
    /// An undefined mode is refused rather than defaulted, because guessing the unit would
    /// label a count with a calendar the workbook never chose.
    /// </exception>
    public static string Format(int days, GanttDurationMode mode)
    {
        ArgumentOutOfRangeException.ThrowIfNegative(days);

        string suffix = mode switch
        {
            GanttDurationMode.CalendarDays => CalendarSuffix,
            GanttDurationMode.WorkingDays => WorkingSuffix,
            _ => throw new ArgumentOutOfRangeException(
                nameof(mode),
                mode,
                "An undefined duration mode must be refused, not defaulted."),
        };

        return string.Create(CultureInfo.InvariantCulture, $"{days} {suffix}");
    }

    /// <summary>The stored catalogue default for the mode key.</summary>
    public static string DefaultText => nameof(GanttDurationMode.CalendarDays);
}
