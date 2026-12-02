namespace GanttCreator.Core;

/// <summary>
/// An immutable working week and holiday set, and the working-day count over a closed
/// date range (R5.25).
/// </summary>
/// <remarks>
/// <para>
/// <b>Pure and Office-free.</b> It is a value over a seven-day mask and a set of holiday
/// day numbers, so it is fully testable without a workbook. Counting walks
/// <see cref="DateOnly"/> day numbers only: no <see cref="DateTime"/>, no time zone and no
/// daylight-saving arithmetic, which is the same reason <see cref="DurationCalculator"/>
/// is <see cref="DateOnly"/>-based.
/// </para>
/// <para>
/// <b>Holidays on non-working days carry no weight.</b> They are still stored, because the
/// user typed them and a later change to the working week may make the day working, but
/// they are never counted and never subtracted twice.
/// </para>
/// </remarks>
public sealed class WorkingDayCalendar
{
    private static readonly DayOfWeek[] _orderedDays =
    [
        DayOfWeek.Monday,
        DayOfWeek.Tuesday,
        DayOfWeek.Wednesday,
        DayOfWeek.Thursday,
        DayOfWeek.Friday,
        DayOfWeek.Saturday,
        DayOfWeek.Sunday,
    ];

    private readonly bool[] _workingByDayOfWeek = new bool[7];
    private readonly HashSet<int> _holidayDayNumbers;
    private readonly int _workingDaysPerWeek;

    /// <summary>The default calendar: Monday to Friday, no holidays.</summary>
    public static WorkingDayCalendar Default { get; } = new(
        [DayOfWeek.Monday, DayOfWeek.Tuesday, DayOfWeek.Wednesday, DayOfWeek.Thursday, DayOfWeek.Friday],
        []);

    /// <summary>Creates a calendar from a working week and a holiday set.</summary>
    /// <param name="workingDays">The working weekdays; at least one is required.</param>
    /// <param name="holidays">The holiday dates; any order, duplicates tolerated.</param>
    /// <exception cref="ArgumentNullException">Thrown when either argument is null.</exception>
    /// <exception cref="ArgumentOutOfRangeException">
    /// Thrown when <paramref name="workingDays"/> carries an undefined <see cref="DayOfWeek"/>.
    /// </exception>
    /// <exception cref="ArgumentException">
    /// Thrown when no weekday is working. A calendar with no working day would make every
    /// duration <c>0 w/d</c>, which is a configuration fault rather than a schedule.
    /// </exception>
    public WorkingDayCalendar(
        IReadOnlyCollection<DayOfWeek> workingDays,
        IReadOnlyCollection<DateOnly> holidays)
    {
        ArgumentNullException.ThrowIfNull(workingDays);
        ArgumentNullException.ThrowIfNull(holidays);

        List<DayOfWeek> ordered = [];
        foreach (DayOfWeek day in workingDays)
        {
            if (!Enum.IsDefined(day))
            {
                throw new ArgumentOutOfRangeException(
                    nameof(workingDays),
                    day,
                    "An undefined DayOfWeek cannot be part of a working week.");
            }

            if (!_workingByDayOfWeek[(int)day])
            {
                _workingByDayOfWeek[(int)day] = true;
                ordered.Add(day);
            }
        }

        if (ordered.Count == 0)
        {
            throw new ArgumentException(
                "A working calendar needs at least one working day.",
                nameof(workingDays));
        }

        WorkingDays = [.. _orderedDays.Where(day => _workingByDayOfWeek[(int)day])];
        _workingDaysPerWeek = WorkingDays.Count;
        Holidays = [.. holidays.Distinct().OrderBy(static date => date.DayNumber)];
        _holidayDayNumbers = [.. Holidays.Select(static date => date.DayNumber)];
    }

    /// <summary>The working weekdays, in Monday-to-Sunday order.</summary>
    public IReadOnlyList<DayOfWeek> WorkingDays { get; }

    /// <summary>The holiday dates, ascending and de-duplicated.</summary>
    public IReadOnlyList<DateOnly> Holidays { get; }

    /// <summary>Returns whether a date is both in the working week and not a holiday.</summary>
    /// <param name="date">The date to test.</param>
    /// <returns><see langword="true"/> for a working day.</returns>
    public bool IsWorkingDay(DateOnly date) =>
        _workingByDayOfWeek[(int)date.DayOfWeek] && !_holidayDayNumbers.Contains(date.DayNumber);

    /// <summary>Counts the working days in an inclusive range.</summary>
    /// <param name="start">The inclusive start date.</param>
    /// <param name="finish">The inclusive finish date.</param>
    /// <returns>The working-day count; zero when the range contains no working day.</returns>
    /// <exception cref="ArgumentOutOfRangeException">
    /// Thrown when <paramref name="finish"/> is before <paramref name="start"/>. The
    /// calculator refuses that span before calling here, so a reversed range is a caller
    /// fault rather than a zero.
    /// </exception>
    /// <remarks>
    /// Whole weeks are counted arithmetically (any seven consecutive days contain each
    /// weekday exactly once) and the trailing remainder is walked, so the cost does not
    /// grow with a multi-year span. Holidays are then subtracted one by one — at most the
    /// catalogue cap — and only when they fall on a working weekday, so a stored holiday
    /// on a non-working day never changes the count.
    /// </remarks>
    public int CountWorkingDays(DateOnly start, DateOnly finish)
    {
        if (finish < start)
        {
            throw new ArgumentOutOfRangeException(
                nameof(finish),
                finish,
                "The finish date must not be before the start date.");
        }

        int total = finish.DayNumber - start.DayNumber + 1;
        int fullWeeks = total / 7;
        int remainder = total - (fullWeeks * 7);
        int count = fullWeeks * _workingDaysPerWeek;

        int remainderStart = finish.DayNumber - remainder + 1;
        for (int dayNumber = remainderStart; dayNumber <= finish.DayNumber; dayNumber++)
        {
            if (_workingByDayOfWeek[(int)DateOnly.FromDayNumber(dayNumber).DayOfWeek])
            {
                count++;
            }
        }

        foreach (int holiday in _holidayDayNumbers)
        {
            if (holiday >= start.DayNumber
                && holiday <= finish.DayNumber
                && _workingByDayOfWeek[(int)DateOnly.FromDayNumber(holiday).DayOfWeek])
            {
                count--;
            }
        }

        return count;
    }
}
