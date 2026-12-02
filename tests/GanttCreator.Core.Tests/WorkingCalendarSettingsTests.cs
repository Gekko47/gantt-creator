using System.Globalization;

namespace GanttCreator.Core.Tests;

/// <summary>
/// R5.25: the two working-calendar settings are read strictly and written canonically.
/// Every refusal below is a positive test: the bad input is constructed and the typed
/// failure is asserted.
/// </summary>
public sealed class WorkingCalendarSettingsTests
{
    [Fact]
    public void The_default_week_parses_with_no_holidays()
    {
        WorkingCalendarOutcome outcome = WorkingCalendarSettings.Parse(
            WorkingCalendarSettings.DefaultWorkingDays,
            WorkingCalendarSettings.EmptyHolidays);

        Assert.True(outcome.Succeeded);
        Assert.Equal(5, outcome.Calendar!.WorkingDays.Count);
        Assert.Empty(outcome.Calendar.Holidays);
    }

    [Fact]
    public void A_stored_calendar_round_trips_through_the_canonical_form()
    {
        WorkingCalendarOutcome outcome = WorkingCalendarSettings.Parse(
            "Wed,Mon,Fri",
            "2026-12-26,2026-12-25");

        // The parse refuses an unsorted list, so a canonical calendar is built from
        // the formatter and read back.
        Assert.False(outcome.Succeeded);
        Assert.Equal(WorkingCalendarRefusal.UnsortedHolidays, outcome.Refusal);

        string days = WorkingCalendarSettings.FormatWorkingDays(
            [DayOfWeek.Friday, DayOfWeek.Monday, DayOfWeek.Wednesday]);
        string holidays = WorkingCalendarSettings.FormatHolidays(
            [new DateOnly(2026, 12, 26), new DateOnly(2026, 12, 25), new DateOnly(2026, 12, 25)]);

        Assert.Equal("Mon,Wed,Fri", days);
        Assert.Equal("2026-12-25,2026-12-26", holidays);

        WorkingCalendarOutcome roundTrip = WorkingCalendarSettings.Parse(days, holidays);
        Assert.True(roundTrip.Succeeded);
        Assert.Equal([DayOfWeek.Monday, DayOfWeek.Wednesday, DayOfWeek.Friday], roundTrip.Calendar!.WorkingDays);
        Assert.Equal(
            [new DateOnly(2026, 12, 25), new DateOnly(2026, 12, 26)],
            roundTrip.Calendar.Holidays);
    }

    [Theory]
    [InlineData("")]
    [InlineData("   ")]
    public void A_blank_working_week_is_refused(string stored)
    {
        WorkingCalendarOutcome outcome = WorkingCalendarSettings.Parse(stored, string.Empty);

        Assert.Equal(WorkingCalendarRefusal.EmptyWorkingWeek, outcome.Refusal);
    }

    [Fact]
    public void An_unknown_day_token_is_refused()
    {
        WorkingCalendarOutcome outcome = WorkingCalendarSettings.Parse("Mon,Funday", string.Empty);

        Assert.Equal(WorkingCalendarRefusal.UnknownDay, outcome.Refusal);
    }

    [Fact]
    public void A_duplicate_day_is_refused()
    {
        WorkingCalendarOutcome outcome = WorkingCalendarSettings.Parse("Mon,Mon", string.Empty);

        Assert.Equal(WorkingCalendarRefusal.DuplicateDay, outcome.Refusal);
    }

    [Fact]
    public void An_empty_holiday_entry_is_refused()
    {
        WorkingCalendarOutcome outcome = WorkingCalendarSettings.Parse(
            WorkingCalendarSettings.DefaultWorkingDays,
            "2026-12-25,,2026-12-26");

        Assert.Equal(WorkingCalendarRefusal.MalformedHolidayList, outcome.Refusal);
    }

    [Theory]
    [InlineData("25/12/2026")]
    [InlineData("2026-13-01")]
    [InlineData("not-a-date")]
    public void A_malformed_holiday_date_is_refused(string stored)
    {
        WorkingCalendarOutcome outcome = WorkingCalendarSettings.Parse(
            WorkingCalendarSettings.DefaultWorkingDays,
            stored);

        Assert.Equal(WorkingCalendarRefusal.MalformedHolidayDate, outcome.Refusal);
    }

    [Fact]
    public void A_duplicate_holiday_is_refused()
    {
        WorkingCalendarOutcome outcome = WorkingCalendarSettings.Parse(
            WorkingCalendarSettings.DefaultWorkingDays,
            "2026-12-25,2026-12-25");

        Assert.Equal(WorkingCalendarRefusal.DuplicateHoliday, outcome.Refusal);
    }

    [Fact]
    public void An_unsorted_holiday_list_is_refused()
    {
        WorkingCalendarOutcome outcome = WorkingCalendarSettings.Parse(
            WorkingCalendarSettings.DefaultWorkingDays,
            "2026-12-26,2026-12-25");

        Assert.Equal(WorkingCalendarRefusal.UnsortedHolidays, outcome.Refusal);
    }

    [Fact]
    public void A_list_over_the_cap_is_refused()
    {
        DateOnly first = new(2026, 1, 1);
        string stored = string.Join(
            ',',
            Enumerable.Range(0, WorkingCalendarSettings.MaximumHolidays + 1)
                .Select(offset => first.AddDays(offset).ToString("yyyy-MM-dd", CultureInfo.InvariantCulture)));

        WorkingCalendarOutcome outcome = WorkingCalendarSettings.Parse(
            WorkingCalendarSettings.DefaultWorkingDays,
            stored);

        Assert.Equal(WorkingCalendarRefusal.TooManyHolidays, outcome.Refusal);
    }

    [Fact]
    public void Formatting_an_over_cap_list_throws()
    {
        DateOnly first = new(2026, 1, 1);
        DateOnly[] dates =
        [
            .. Enumerable.Range(0, WorkingCalendarSettings.MaximumHolidays + 1)
                .Select(offset => first.AddDays(offset)),
        ];

        Assert.Throws<ArgumentOutOfRangeException>(
            () => WorkingCalendarSettings.FormatHolidays(dates));
    }

    [Fact]
    public void Formatting_an_empty_week_throws()
    {
        Assert.Throws<ArgumentException>(() => WorkingCalendarSettings.FormatWorkingDays([]));
    }

    [Fact]
    public void Null_settings_arguments_are_refused()
    {
        Assert.Throws<ArgumentNullException>(() => WorkingCalendarSettings.FormatWorkingDays(null!));
        Assert.Throws<ArgumentNullException>(() => WorkingCalendarSettings.FormatHolidays(null!));
    }

    [Theory]
    [InlineData("CalendarDays", GanttDurationMode.CalendarDays)]
    [InlineData("WorkingDays", GanttDurationMode.WorkingDays)]
    public void The_duration_mode_parses_exact_ordinal_text(string stored, GanttDurationMode expected)
    {
        Assert.True(GanttDurationModes.TryParse(stored, out GanttDurationMode mode));
        Assert.Equal(expected, mode);
    }

    [Theory]
    [InlineData("")]
    [InlineData("calendarDays")]
    [InlineData("Working")]
    public void An_unknown_duration_mode_is_refused(string stored)
    {
        Assert.False(GanttDurationModes.TryParse(stored, out _));
    }

    [Theory]
    [InlineData(0, GanttDurationMode.CalendarDays, "0 c/d")]
    [InlineData(5, GanttDurationMode.CalendarDays, "5 c/d")]
    [InlineData(0, GanttDurationMode.WorkingDays, "0 w/d")]
    [InlineData(262, GanttDurationMode.WorkingDays, "262 w/d")]
    public void The_duration_text_is_one_invariant_form(
        int days,
        GanttDurationMode mode,
        string expected)
    {
        Assert.Equal(expected, GanttDurationModes.Format(days, mode));
    }

    [Fact]
    public void A_negative_count_or_undefined_mode_is_refused_by_the_formatter()
    {
        Assert.Throws<ArgumentOutOfRangeException>(
            () => GanttDurationModes.Format(-1, GanttDurationMode.CalendarDays));
        Assert.Throws<ArgumentOutOfRangeException>(
            () => GanttDurationModes.Format(1, (GanttDurationMode)9));
    }

    private static Dictionary<string, string> ResolvableSettings() => new(StringComparer.Ordinal)
    {
        [GanttDurationModes.SettingKey] = nameof(GanttDurationMode.WorkingDays),
        [WorkingCalendarSettings.WorkingDaysKey] = "Mon,Tue,Wed,Thu,Fri",
        [WorkingCalendarSettings.WorkingHolidaysKey] = "2026-12-25",
    };

    [Fact]
    public void Resolving_a_complete_map_returns_the_mode_and_calendar()
    {
        Assert.True(WorkingCalendarSettings.TryResolve(
            ResolvableSettings(),
            out GanttDurationMode mode,
            out WorkingDayCalendar? calendar));

        Assert.Equal(GanttDurationMode.WorkingDays, mode);
        Assert.NotNull(calendar);
        Assert.Single(calendar.Holidays);
    }

    [Fact]
    public void Resolving_refuses_a_missing_mode_or_calendar_key()
    {
        Dictionary<string, string> missingMode = ResolvableSettings();
        _ = missingMode.Remove(GanttDurationModes.SettingKey);
        Assert.False(WorkingCalendarSettings.TryResolve(missingMode, out _, out _));

        Dictionary<string, string> missingDays = ResolvableSettings();
        _ = missingDays.Remove(WorkingCalendarSettings.WorkingDaysKey);
        Assert.False(WorkingCalendarSettings.TryResolve(missingDays, out _, out _));

        Dictionary<string, string> missingHolidays = ResolvableSettings();
        _ = missingHolidays.Remove(WorkingCalendarSettings.WorkingHolidaysKey);
        Assert.False(WorkingCalendarSettings.TryResolve(missingHolidays, out _, out _));
    }

    [Fact]
    public void Resolving_refuses_an_unreadable_value()
    {
        Dictionary<string, string> badMode = ResolvableSettings();
        badMode[GanttDurationModes.SettingKey] = "Working";

        Dictionary<string, string> badWeek = ResolvableSettings();
        badWeek[WorkingCalendarSettings.WorkingDaysKey] = "Mon,Funday";

        Dictionary<string, string> badHoliday = ResolvableSettings();
        badHoliday[WorkingCalendarSettings.WorkingHolidaysKey] = "25/12/2026";

        Assert.False(WorkingCalendarSettings.TryResolve(badMode, out _, out _));
        Assert.False(WorkingCalendarSettings.TryResolve(badWeek, out _, out _));
        Assert.False(WorkingCalendarSettings.TryResolve(badHoliday, out _, out _));
    }

    [Fact]
    public void Resolving_a_null_map_is_refused()
    {
        Assert.False(WorkingCalendarSettings.TryResolve(null!, out _, out _));
    }
}
