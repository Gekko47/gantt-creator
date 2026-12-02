namespace GanttCreator.Core.Tests;

/// <summary>
/// R5.25: the working calendar counts only working weekdays that are not holidays, is
/// inclusive of both endpoints, and is a pure value over <see cref="DateOnly"/>.
/// </summary>
public sealed class WorkingDayCalendarTests
{
    private static DateOnly On(int month, int day) => new(2026, month, day);

    [Fact]
    public void The_default_calendar_is_monday_to_friday()
    {
        WorkingDayCalendar calendar = WorkingDayCalendar.Default;

        Assert.Equal(
            [DayOfWeek.Monday, DayOfWeek.Tuesday, DayOfWeek.Wednesday, DayOfWeek.Thursday, DayOfWeek.Friday],
            calendar.WorkingDays);
        Assert.Empty(calendar.Holidays);
        Assert.True(calendar.IsWorkingDay(On(4, 20)));
        Assert.False(calendar.IsWorkingDay(On(4, 18)));
        Assert.False(calendar.IsWorkingDay(On(4, 19)));
    }

    [Theory]
    [InlineData(20, 20, 1)]
    [InlineData(20, 22, 3)]
    [InlineData(17, 20, 2)]
    [InlineData(18, 19, 0)]
    public void An_inclusive_range_counts_only_working_days(int startDay, int finishDay, int expected)
    {
        Assert.Equal(
            expected,
            WorkingDayCalendar.Default.CountWorkingDays(On(4, startDay), On(4, finishDay)));
    }

    [Fact]
    public void A_custom_week_is_honoured()
    {
        // Sunday to Thursday: Friday and Saturday are the weekend.
        WorkingDayCalendar calendar = new(
            [DayOfWeek.Sunday, DayOfWeek.Monday, DayOfWeek.Tuesday, DayOfWeek.Wednesday, DayOfWeek.Thursday],
            []);

        // Friday 17 April to Monday 20 April: Sunday and Monday count.
        Assert.Equal(2, calendar.CountWorkingDays(On(4, 17), On(4, 20)));
        Assert.False(calendar.IsWorkingDay(On(4, 17)));
        Assert.True(calendar.IsWorkingDay(On(4, 19)));
    }

    [Fact]
    public void A_holiday_inside_the_range_on_a_working_day_is_excluded()
    {
        WorkingDayCalendar calendar = new(
            [DayOfWeek.Monday, DayOfWeek.Tuesday, DayOfWeek.Wednesday, DayOfWeek.Thursday, DayOfWeek.Friday],
            [On(4, 20)]);

        // Monday 20 April to Wednesday 22 April: three weekdays, one is a holiday.
        Assert.Equal(2, calendar.CountWorkingDays(On(4, 20), On(4, 22)));
        Assert.False(calendar.IsWorkingDay(On(4, 20)));
    }

    [Fact]
    public void A_holiday_outside_the_range_changes_nothing()
    {
        WorkingDayCalendar calendar = new(
            [DayOfWeek.Monday, DayOfWeek.Tuesday, DayOfWeek.Wednesday, DayOfWeek.Thursday, DayOfWeek.Friday],
            [On(12, 25)]);

        Assert.Equal(2, calendar.CountWorkingDays(On(4, 17), On(4, 20)));
    }

    [Fact]
    public void A_holiday_on_a_non_working_day_is_stored_but_ignored()
    {
        WorkingDayCalendar calendar = new(
            [DayOfWeek.Monday, DayOfWeek.Tuesday, DayOfWeek.Wednesday, DayOfWeek.Thursday, DayOfWeek.Friday],
            [On(4, 18)]);

        // Saturday is not a working day, so it was never counted.
        Assert.Equal(2, calendar.CountWorkingDays(On(4, 17), On(4, 20)));
        Assert.Equal([On(4, 18)], calendar.Holidays);
    }

    [Fact]
    public void A_stored_holiday_becomes_effective_when_the_day_is_made_working()
    {
        // The owner ruling behind Q4: the date is kept, so a later working-week edit
        // makes it count without the analyst re-entering it.
        DateOnly saturdayHoliday = On(4, 18);

        WorkingDayCalendar weekdays = new(
            [DayOfWeek.Monday, DayOfWeek.Tuesday, DayOfWeek.Wednesday, DayOfWeek.Thursday, DayOfWeek.Friday],
            [saturdayHoliday]);

        WorkingDayCalendar sixDayWeekWithoutHoliday = new(
            [DayOfWeek.Monday, DayOfWeek.Tuesday, DayOfWeek.Wednesday, DayOfWeek.Thursday, DayOfWeek.Friday, DayOfWeek.Saturday],
            []);

        WorkingDayCalendar sixDayWeekWithHoliday = new(
            [DayOfWeek.Monday, DayOfWeek.Tuesday, DayOfWeek.Wednesday, DayOfWeek.Thursday, DayOfWeek.Friday, DayOfWeek.Saturday],
            [saturdayHoliday]);

        // Friday 17 to Monday 20: Mon–Fri counts Friday and Monday; the six-day week
        // adds Saturday, and the stored holiday takes it back out.
        Assert.Equal(2, weekdays.CountWorkingDays(On(4, 17), On(4, 20)));
        Assert.Equal(3, sixDayWeekWithoutHoliday.CountWorkingDays(On(4, 17), On(4, 20)));
        Assert.Equal(2, sixDayWeekWithHoliday.CountWorkingDays(On(4, 17), On(4, 20)));
    }

    [Theory]
    [InlineData(2024, 262)]
    [InlineData(2026, 261)]
    public void A_whole_year_counts_every_weekday_including_a_leap_year(int year, int expected)
    {
        Assert.Equal(
            expected,
            WorkingDayCalendar.Default.CountWorkingDays(new DateOnly(year, 1, 1), new DateOnly(year, 12, 31)));
    }

    [Fact]
    public void The_holiday_list_is_sorted_and_de_duplicated()
    {
        WorkingDayCalendar calendar = new(
            [DayOfWeek.Monday],
            [On(4, 22), On(4, 20), On(4, 22)]);

        Assert.Equal([On(4, 20), On(4, 22)], calendar.Holidays);
    }

    [Fact]
    public void A_calendar_with_no_working_day_is_refused()
    {
        Assert.Throws<ArgumentException>(() => new WorkingDayCalendar([], []));
    }

    [Fact]
    public void An_undefined_weekday_is_refused()
    {
        Assert.Throws<ArgumentOutOfRangeException>(() => new WorkingDayCalendar([(DayOfWeek)9], []));
    }

    [Fact]
    public void A_reversed_range_is_a_caller_fault_not_a_zero()
    {
        Assert.Throws<ArgumentOutOfRangeException>(
            () => WorkingDayCalendar.Default.CountWorkingDays(On(4, 20), On(4, 17)));
    }

    [Fact]
    public void Null_arguments_are_refused()
    {
        Assert.Throws<ArgumentNullException>(() => new WorkingDayCalendar(null!, []));
        Assert.Throws<ArgumentNullException>(() => new WorkingDayCalendar([DayOfWeek.Monday], null!));
    }
}
