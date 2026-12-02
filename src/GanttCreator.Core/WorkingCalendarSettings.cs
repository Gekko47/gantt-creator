using System.Globalization;

namespace GanttCreator.Core;

/// <summary>Why a stored working calendar could not be read (R5.25).</summary>
public enum WorkingCalendarRefusal
{
    /// <summary>The working-week text is blank or not a comma-separated day list.</summary>
    EmptyWorkingWeek = 0,

    /// <summary>A stored day token is not one of <c>Mon</c>…<c>Sun</c>.</summary>
    UnknownDay = 1,

    /// <summary>A stored day token appears twice.</summary>
    DuplicateDay = 2,

    /// <summary>The holiday text contains an empty entry.</summary>
    MalformedHolidayList = 3,

    /// <summary>A stored holiday is not an ISO <c>yyyy-MM-dd</c> date.</summary>
    MalformedHolidayDate = 4,

    /// <summary>A stored holiday appears twice.</summary>
    DuplicateHoliday = 5,

    /// <summary>A stored holiday list is not in ascending order.</summary>
    UnsortedHolidays = 6,

    /// <summary>A stored holiday list exceeds <see cref="WorkingCalendarSettings.MaximumHolidays"/>.</summary>
    TooManyHolidays = 7,
}

/// <summary>The typed result of reading the two working-calendar settings.</summary>
/// <param name="Calendar">The parsed calendar, or <see langword="null"/> on refusal.</param>
/// <param name="Refusal">The typed refusal, or <see langword="null"/>.</param>
public sealed record WorkingCalendarOutcome(
    WorkingDayCalendar? Calendar,
    WorkingCalendarRefusal? Refusal)
{
    /// <summary>Gets whether the calendar was read.</summary>
    public bool Succeeded => Calendar is not null && Refusal is null;
}

/// <summary>
/// Reads and writes the two workbook-scoped working-calendar settings (R5.25).
/// </summary>
/// <remarks>
/// <para>
/// <b>Two keys, one calendar.</b> <c>WorkingDays</c> holds the week as ordered invariant
/// three-letter tokens and <c>WorkingHolidays</c> holds the ISO dates, exactly as the
/// <c>HiddenColumns</c> key holds its list in one cell. The calendar is a workbook setting,
/// so it lives in <c>tblGanttSettings</c> on the VeryHidden configuration worksheet and is
/// never a schedule row or a visible-sheet cell.
/// </para>
/// <para>
/// <b>The parse refuses rather than defaults.</b> An unreadable calendar is refused with a
/// named reason: silently falling back to Monday–Friday would change every duration in the
/// workbook while looking like a healthy configuration. Duplicates and unsorted dates are
/// refused for the same reason they cannot occur through <see cref="FormatHolidays"/> —
/// the form is the only writer, so either one means the cell was hand-edited or damaged.
/// </para>
/// </remarks>
public static class WorkingCalendarSettings
{
    /// <summary>The settings key that stores the working week (schema version 33).</summary>
    public const string WorkingDaysKey = "WorkingDays";

    /// <summary>The settings key that stores the holiday dates (schema version 33).</summary>
    public const string WorkingHolidaysKey = "WorkingHolidays";

    /// <summary>The stored default working week.</summary>
    public const string DefaultWorkingDays = "Mon,Tue,Wed,Thu,Fri";

    /// <summary>The empty stored holiday list.</summary>
    public const string EmptyHolidays = "";

    /// <summary>The documented holiday-list ceiling.</summary>
    public const int MaximumHolidays = 512;

    private const string _holidayFormat = "yyyy-MM-dd";

    private static readonly string[] _dayTokens =
        ["Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun"];

    /// <summary>
    /// Returns whether a settings key is workbook-global and may never be a per-chart
    /// override.
    /// </summary>
    /// <param name="key">The setting key, or null.</param>
    /// <returns><see langword="true"/> for <c>WorkingDays</c> and <c>WorkingHolidays</c>.</returns>
    /// <remarks>
    /// One calendar is shared by every chart sheet (owner decision 2026-12-02), so a
    /// chart that overrode the week or the holidays would make two charts disagree about
    /// the same duration. The configuration reader refuses such a row rather than
    /// applying it, and this predicate is the single statement of the rule.
    /// </remarks>
    public static bool IsGlobalOnlyKey(string? key) =>
        key is WorkingDaysKey or WorkingHolidaysKey;

    /// <summary>
    /// Resolves the display mode and the workbook calendar from one settings map.
    /// </summary>
    /// <param name="settings">The validated settings map, global or chart-resolved.</param>
    /// <param name="mode">The display mode when successful.</param>
    /// <param name="calendar">The workbook calendar when successful.</param>
    /// <returns><see langword="true"/> when both settings were read and parsed.</returns>
    /// <remarks>
    /// The map has already passed the configuration reader's strict validation, so a
    /// failure here means it was damaged after that read. Returning a failure rather
    /// than a Monday–Friday default keeps the orchestrator's refusal honest about which
    /// key is unusable.
    /// </remarks>
    public static bool TryResolve(
        IReadOnlyDictionary<string, string> settings,
        out GanttDurationMode mode,
        out WorkingDayCalendar? calendar)
    {
        mode = GanttDurationModes.Default;
        calendar = null;
        if (settings is null
            || !settings.TryGetValue(GanttDurationModes.SettingKey, out string? storedMode)
            || !GanttDurationModes.TryParse(storedMode, out mode)
            || !settings.TryGetValue(WorkingDaysKey, out string? storedDays)
            || !settings.TryGetValue(WorkingHolidaysKey, out string? storedHolidays))
        {
            return false;
        }

        WorkingCalendarOutcome outcome = Parse(storedDays, storedHolidays);
        calendar = outcome.Calendar;
        return outcome.Succeeded;
    }

    /// <summary>Reads the two stored settings into one calendar.</summary>
    /// <param name="workingDays">The stored working-week text.</param>
    /// <param name="holidays">The stored holiday text, or blank for none.</param>
    /// <returns>The calendar, or the first refusal in storage order.</returns>
    public static WorkingCalendarOutcome Parse(string? workingDays, string? holidays)
    {
        if (string.IsNullOrWhiteSpace(workingDays))
        {
            return new WorkingCalendarOutcome(null, WorkingCalendarRefusal.EmptyWorkingWeek);
        }

        List<DayOfWeek> days = [];
        bool[] seen = new bool[7];
        foreach (string part in workingDays.Split(',', StringSplitOptions.None))
        {
            string token = part.Trim();
            int index = Array.IndexOf(_dayTokens, token);
            if (index < 0)
            {
                return new WorkingCalendarOutcome(null, WorkingCalendarRefusal.UnknownDay);
            }

            if (seen[index])
            {
                return new WorkingCalendarOutcome(null, WorkingCalendarRefusal.DuplicateDay);
            }

            seen[index] = true;
            days.Add(ToDayOfWeek(index));
        }

        if (days.Count == 0)
        {
            return new WorkingCalendarOutcome(null, WorkingCalendarRefusal.EmptyWorkingWeek);
        }

        List<DateOnly> dates = [];
        if (!string.IsNullOrWhiteSpace(holidays))
        {
            foreach (string part in holidays.Split(',', StringSplitOptions.None))
            {
                string text = part.Trim();
                if (text.Length == 0)
                {
                    return new WorkingCalendarOutcome(
                        null,
                        WorkingCalendarRefusal.MalformedHolidayList);
                }

                if (!DateOnly.TryParseExact(
                        text,
                        _holidayFormat,
                        CultureInfo.InvariantCulture,
                        DateTimeStyles.None,
                        out DateOnly date))
                {
                    return new WorkingCalendarOutcome(
                        null,
                        WorkingCalendarRefusal.MalformedHolidayDate);
                }

                if (dates.Count > 0)
                {
                    int previous = dates[^1].DayNumber;
                    if (date.DayNumber == previous)
                    {
                        return new WorkingCalendarOutcome(
                            null,
                            WorkingCalendarRefusal.DuplicateHoliday);
                    }

                    if (date.DayNumber < previous)
                    {
                        return new WorkingCalendarOutcome(
                            null,
                            WorkingCalendarRefusal.UnsortedHolidays);
                    }
                }

                if (dates.Count == MaximumHolidays)
                {
                    return new WorkingCalendarOutcome(null, WorkingCalendarRefusal.TooManyHolidays);
                }

                dates.Add(date);
            }
        }

        return new WorkingCalendarOutcome(new WorkingDayCalendar(days, dates), null);
    }

    /// <summary>Writes a working week as its canonical stored text.</summary>
    /// <param name="workingDays">The working weekdays.</param>
    /// <returns>Monday-to-Sunday tokens, comma-separated without spaces.</returns>
    /// <exception cref="ArgumentNullException">Thrown when <paramref name="workingDays"/> is null.</exception>
    /// <exception cref="ArgumentException">Thrown when no weekday is working.</exception>
    public static string FormatWorkingDays(IReadOnlyCollection<DayOfWeek> workingDays)
    {
        ArgumentNullException.ThrowIfNull(workingDays);
        if (workingDays.Count == 0)
        {
            throw new ArgumentException(
                "A working calendar needs at least one working day.",
                nameof(workingDays));
        }

        HashSet<DayOfWeek> set = [.. workingDays];
        List<string> tokens = [];
        for (int index = 0; index < _dayTokens.Length; index++)
        {
            if (set.Contains(ToDayOfWeek(index)))
            {
                tokens.Add(_dayTokens[index]);
            }
        }

        return string.Join(',', tokens);
    }

    /// <summary>Writes a holiday list as its canonical stored text.</summary>
    /// <param name="holidays">The holiday dates.</param>
    /// <returns>Ascending, de-duplicated ISO dates, or an empty string.</returns>
    /// <exception cref="ArgumentNullException">Thrown when <paramref name="holidays"/> is null.</exception>
    /// <exception cref="ArgumentOutOfRangeException">
    /// Thrown when the list exceeds <see cref="MaximumHolidays"/>.
    /// </exception>
    public static string FormatHolidays(IEnumerable<DateOnly> holidays)
    {
        ArgumentNullException.ThrowIfNull(holidays);

        List<DateOnly> ordered = [.. holidays.Distinct().OrderBy(static date => date.DayNumber)];
        ArgumentOutOfRangeException.ThrowIfGreaterThan(ordered.Count, MaximumHolidays);

        return string.Join(
            ',',
            ordered.Select(static date => date.ToString(_holidayFormat, CultureInfo.InvariantCulture)));
    }

    private static DayOfWeek ToDayOfWeek(int tokenIndex) => (DayOfWeek)((tokenIndex + 1) % 7);
}
