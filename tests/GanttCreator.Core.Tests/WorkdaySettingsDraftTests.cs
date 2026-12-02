namespace GanttCreator.Core.Tests;

/// <summary>
/// R5.25: the Work day settings dialog's pending state is validated in Core, so the form
/// only mirrors it and the OK commit has one testable authority.
/// </summary>
public sealed class WorkdaySettingsDraftTests
{
    private static WorkdaySettingsDraft DefaultDraft() => new(
        [DayOfWeek.Monday, DayOfWeek.Tuesday, DayOfWeek.Wednesday, DayOfWeek.Thursday, DayOfWeek.Friday],
        []);

    [Fact]
    public void A_default_draft_formats_the_approved_week_and_no_holidays()
    {
        Assert.True(DefaultDraft().TryFormat(out string days, out string holidays, out var refusal));

        Assert.Null(refusal);
        Assert.Equal("Mon,Tue,Wed,Thu,Fri", days);
        Assert.Equal(string.Empty, holidays);
    }

    [Fact]
    public void A_cleared_working_day_is_refused_at_commit()
    {
        WorkdaySettingsDraft draft = DefaultDraft();
        foreach (DayOfWeek day in Enum.GetValues<DayOfWeek>())
        {
            draft.SetWorkingDay(day, false);
        }

        Assert.False(draft.TryFormat(out _, out _, out var refusal));
        Assert.Equal(WorkdayDraftRefusal.NoWorkingDay, refusal);
    }

    [Fact]
    public void Adding_the_same_holiday_twice_is_refused()
    {
        WorkdaySettingsDraft draft = DefaultDraft();
        DateOnly holiday = new(2026, 12, 25);

        Assert.Null(draft.TryAddHoliday(holiday));
        Assert.Equal(WorkdayDraftRefusal.DuplicateHoliday, draft.TryAddHoliday(holiday));
        Assert.Single(draft.Holidays);
    }

    [Fact]
    public void Adding_a_holiday_on_a_non_working_day_is_accepted_and_stored()
    {
        // Q4: the date is kept and ignored while the day is non-working; it becomes
        // effective if the working week later makes that day working.
        WorkdaySettingsDraft draft = DefaultDraft();

        Assert.Null(draft.TryAddHoliday(new DateOnly(2026, 4, 18)));
        Assert.Single(draft.Holidays);
        Assert.Equal(2, draft.ToCalendar().CountWorkingDays(new DateOnly(2026, 4, 17), new DateOnly(2026, 4, 20)));
    }

    [Fact]
    public void Holidays_are_kept_ascending()
    {
        WorkdaySettingsDraft draft = DefaultDraft();
        _ = draft.TryAddHoliday(new DateOnly(2026, 12, 26));
        _ = draft.TryAddHoliday(new DateOnly(2026, 12, 25));

        Assert.Equal(
            [new DateOnly(2026, 12, 25), new DateOnly(2026, 12, 26)],
            draft.Holidays);
    }

    [Fact]
    public void The_holiday_cap_is_refused_and_clear_all_restores_an_empty_list()
    {
        WorkdaySettingsDraft draft = DefaultDraft();
        DateOnly first = new(2026, 1, 1);
        for (int offset = 0; offset < WorkingCalendarSettings.MaximumHolidays; offset++)
        {
            Assert.Null(draft.TryAddHoliday(first.AddDays(offset)));
        }

        Assert.Equal(
            WorkdayDraftRefusal.TooManyHolidays,
            draft.TryAddHoliday(first.AddDays(WorkingCalendarSettings.MaximumHolidays)));

        draft.ClearHolidays();
        Assert.Empty(draft.Holidays);
    }

    [Fact]
    public void An_undefined_weekday_is_refused()
    {
        Assert.Throws<ArgumentOutOfRangeException>(
            () => DefaultDraft().SetWorkingDay((DayOfWeek)9, true));
    }
}
