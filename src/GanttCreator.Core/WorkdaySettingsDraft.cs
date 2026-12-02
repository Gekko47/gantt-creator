namespace GanttCreator.Core;

/// <summary>Why a work day settings draft could not be committed (R5.25).</summary>
public enum WorkdayDraftRefusal
{
    /// <summary>No weekday is selected, so every duration would read <c>0 w/d</c>.</summary>
    NoWorkingDay = 0,

    /// <summary>The same holiday date was added twice.</summary>
    DuplicateHoliday = 1,

    /// <summary>The holiday list would exceed <see cref="WorkingCalendarSettings.MaximumHolidays"/>.</summary>
    TooManyHolidays = 2,
}

/// <summary>
/// The pending state of the Work day settings form, with the validation the OK button
/// applies (R5.25).
/// </summary>
/// <remarks>
/// <para>
/// It is a mutable draft rather than a form-owned bag of controls so the rules are
/// testable without creating a window: the AddIn form only mirrors this object, and
/// <see cref="TryFormat"/> is the one place the OK commit is validated and canonicalised.
/// </para>
/// <para>
/// Adding a holiday on a day that is not currently working is deliberately allowed. The
/// owner ruling is that the date is kept and ignored while the day stays non-working, and
/// becomes effective if the working week later makes that day working.
/// </para>
/// </remarks>
public sealed class WorkdaySettingsDraft
{
    private readonly HashSet<DayOfWeek> _workingDays;
    private readonly List<DateOnly> _holidays;

    /// <summary>Creates a draft from the stored calendar.</summary>
    /// <param name="workingDays">The stored working weekdays.</param>
    /// <param name="holidays">The stored holiday dates; any order, duplicates tolerated.</param>
    /// <exception cref="ArgumentNullException">Thrown when either argument is null.</exception>
    /// <exception cref="ArgumentOutOfRangeException">
    /// Thrown when a weekday is undefined.
    /// </exception>
    public WorkdaySettingsDraft(
        IEnumerable<DayOfWeek> workingDays,
        IEnumerable<DateOnly> holidays)
    {
        ArgumentNullException.ThrowIfNull(workingDays);
        ArgumentNullException.ThrowIfNull(holidays);

        _workingDays = [.. workingDays];
        foreach (DayOfWeek day in _workingDays)
        {
            if (!Enum.IsDefined(day))
            {
                throw new ArgumentOutOfRangeException(
                    nameof(workingDays),
                    day,
                    "An undefined DayOfWeek cannot be part of a working week.");
            }
        }

        _holidays = [.. holidays.Distinct().OrderBy(static date => date.DayNumber)];
    }

    /// <summary>The selected working weekdays, in no particular order.</summary>
    public IReadOnlyCollection<DayOfWeek> WorkingDays => _workingDays;

    /// <summary>The holiday dates, ascending and de-duplicated.</summary>
    /// <remarks>
    /// A copy, not the live list behind a read-only interface: a caller could otherwise cast
    /// it back to <see cref="List{T}"/> and bypass the duplicate and cap checks.
    /// </remarks>
    public IReadOnlyList<DateOnly> Holidays => [.. _holidays];

    /// <summary>Returns whether a weekday is selected.</summary>
    /// <param name="day">The weekday.</param>
    /// <returns><see langword="true"/> when the day is selected.</returns>
    public bool IsWorkingDay(DayOfWeek day) => _workingDays.Contains(day);

    /// <summary>Selects or clears one weekday.</summary>
    /// <param name="day">The weekday.</param>
    /// <param name="working">Whether the day should be a working day.</param>
    /// <exception cref="ArgumentOutOfRangeException">Thrown when the day is undefined.</exception>
    public void SetWorkingDay(DayOfWeek day, bool working)
    {
        if (!Enum.IsDefined(day))
        {
            throw new ArgumentOutOfRangeException(
                nameof(day),
                day,
                "An undefined DayOfWeek cannot be part of a working week.");
        }

        _ = working ? _workingDays.Add(day) : _workingDays.Remove(day);
    }

    /// <summary>Adds one holiday date.</summary>
    /// <param name="date">The holiday.</param>
    /// <returns>The typed refusal, or <see langword="null"/> when it was added.</returns>
    public WorkdayDraftRefusal? TryAddHoliday(DateOnly date)
    {
        if (_holidays.Contains(date))
        {
            return WorkdayDraftRefusal.DuplicateHoliday;
        }

        if (_holidays.Count >= WorkingCalendarSettings.MaximumHolidays)
        {
            return WorkdayDraftRefusal.TooManyHolidays;
        }

        _holidays.Add(date);
        _holidays.Sort(static (left, right) => left.DayNumber.CompareTo(right.DayNumber));
        return null;
    }

    /// <summary>Removes one holiday date, if present.</summary>
    /// <param name="date">The holiday.</param>
    public void RemoveHoliday(DateOnly date) => _ = _holidays.Remove(date);

    /// <summary>Clears every holiday.</summary>
    public void ClearHolidays() => _holidays.Clear();

    /// <summary>Builds the two stored setting values, or refuses.</summary>
    /// <param name="workingDays">The canonical <c>WorkingDays</c> text.</param>
    /// <param name="holidays">The canonical <c>WorkingHolidays</c> text.</param>
    /// <param name="refusal">The typed refusal, or <see langword="null"/> on success.</param>
    /// <returns><see langword="true"/> when both values were produced.</returns>
    public bool TryFormat(
        out string workingDays,
        out string holidays,
        out WorkdayDraftRefusal? refusal)
    {
        workingDays = string.Empty;
        holidays = string.Empty;
        refusal = null;

        if (_workingDays.Count == 0)
        {
            refusal = WorkdayDraftRefusal.NoWorkingDay;
            return false;
        }

        if (_holidays.Count > WorkingCalendarSettings.MaximumHolidays)
        {
            refusal = WorkdayDraftRefusal.TooManyHolidays;
            return false;
        }

        workingDays = WorkingCalendarSettings.FormatWorkingDays([.. _workingDays]);
        holidays = WorkingCalendarSettings.FormatHolidays(_holidays);
        return true;
    }

    /// <summary>Builds the calendar these settings describe, for the form's preview.</summary>
    /// <returns>The calendar.</returns>
    public WorkingDayCalendar ToCalendar() => new(_workingDays, _holidays);
}
