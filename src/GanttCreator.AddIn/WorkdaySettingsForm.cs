using System.Diagnostics.CodeAnalysis;
using System.Globalization;
using GanttCreator.Core;

namespace GanttCreator.AddIn;

/// <summary>
/// WinForms modal dialog for R5.25's workbook working calendar: the working week and the
/// custom public/bank holiday list.
/// </summary>
/// <remarks>
/// <para>
/// It runs on the Excel main STA thread via <c>ShowDialog</c>, carries no new dependency and
/// is fully offline. The dialog edits a <see cref="WorkdaySettingsDraft"/>; the OK commit and
/// every rule it applies live in that Core type, so this window mirrors state rather than
/// deciding it.
/// </para>
/// <para>
/// <b>Dates are displayed through the workbook's own format authority.</b> The list renders
/// each holiday with <see cref="GanttDateFormatting.Format"/> under the stored
/// <see cref="GanttDateDisplayFormat"/>, so the form and the table cannot spell a date two
/// ways, while the stored value stays ISO (<c>yyyy-MM-dd</c>). A future user-selectable date
/// format extends that authority, not this dialog.
/// </para>
/// <para>
/// Cancel mutates nothing: the caller writes only after <c>DialogResult.OK</c>, and a refused
/// write is reported by the caller while the stored calendar stays as it was.
/// </para>
/// </remarks>
internal sealed partial class WorkdaySettingsForm : Form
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

    private readonly WorkdaySettingsDraft _draft;
    private readonly GanttDateDisplayFormat _dateFormat;
    private readonly DateOnly? _chartStart;
    private readonly DateOnly? _chartFinish;
    private readonly CheckBox[] _dayChecks = new CheckBox[7];
    private readonly ListView _holidays = new();
    private readonly Label _status = new();
    private readonly Label _preview = new();
    private readonly Button _ok = new();

    /// <summary>Creates the dialog over the stored calendar.</summary>
    /// <param name="draft">The pending state to edit.</param>
    /// <param name="dateFormat">The workbook's date display format.</param>
    /// <param name="chartStart">
    /// The chart's effective plot start, or null when no chart range is known. When both ends are
    /// supplied the preview leads with that range, so a pending week shows its effect on the
    /// user's own chart and not only on the two fixed examples.
    /// </param>
    /// <param name="chartFinish">The chart's effective plot finish, or null.</param>
    /// <exception cref="ArgumentNullException">Thrown when <paramref name="draft"/> is null.</exception>
    /// <exception cref="ArgumentOutOfRangeException">
    /// Thrown when <paramref name="dateFormat"/> is undefined.
    /// </exception>
    /// <remarks>
    /// A half-supplied chart range draws no chart line rather than a span the chart is not
    /// plotting; the caller resolves both ends from the same state and supplies neither or both.
    /// </remarks>
    internal WorkdaySettingsForm(
        WorkdaySettingsDraft draft,
        GanttDateDisplayFormat dateFormat,
        DateOnly? chartStart = null,
        DateOnly? chartFinish = null)
    {
        ArgumentNullException.ThrowIfNull(draft);
        if (!Enum.IsDefined(dateFormat))
        {
            throw new ArgumentOutOfRangeException(
                nameof(dateFormat),
                dateFormat,
                "An undefined date display format must be refused, not defaulted.");
        }

        _draft = draft;
        _dateFormat = dateFormat;
        _chartStart = chartStart;
        _chartFinish = chartFinish;
        InitializeComponent();
        LoadDraft();
        RefreshHolidays();
        RefreshPreview();
    }

    /// <summary>Builds the two stored setting values from the dialog's state.</summary>
    /// <param name="workingDays">The canonical <c>WorkingDays</c> text.</param>
    /// <param name="holidays">The canonical <c>WorkingHolidays</c> text.</param>
    /// <returns><see langword="true"/> when the dialog may commit.</returns>
    [SuppressMessage(
        "Microsoft.Globalization",
        "CA1303:Do not pass literals as localized parameters",
        Justification = "Dialog UI strings are not localized in this release.")]
    internal bool TryBuild(out string workingDays, out string holidays)
    {
        if (_draft.TryFormat(out workingDays, out holidays, out WorkdayDraftRefusal? refusal))
        {
            _status.Text = string.Empty;
            return true;
        }

        _status.Text = refusal switch
        {
            WorkdayDraftRefusal.NoWorkingDay => "At least one day must be a working day.",
            WorkdayDraftRefusal.DuplicateHoliday => "That date is already in the holiday list.",
            WorkdayDraftRefusal.TooManyHolidays =>
                $"The holiday list may hold at most {WorkingCalendarSettings.MaximumHolidays} dates.",
            _ => "The working calendar is not valid.",
        };
        return false;
    }

    protected override void Dispose(bool disposing)
    {
        if (disposing)
        {
            _holidays.Dispose();
            _status.Dispose();
            _preview.Dispose();
            _ok.Dispose();
            foreach (CheckBox check in _dayChecks)
            {
                check.Dispose();
            }
        }

        base.Dispose(disposing);
    }

    [SuppressMessage(
        "Microsoft.Globalization",
        "CA1303:Do not pass literals as localized parameters",
        Justification = "Dialog UI strings are not localized in this release.")]
    private void InitializeComponent()
    {
        SuspendLayout();

        Text = "Work day settings";
        // A fixed dialog: the holiday list scrolls, so growing the window would only add
        // empty space. A fixed size also keeps OK and Cancel reachable at every display
        // scaling, which a resizable minimum once clipped.
        FormBorderStyle = FormBorderStyle.FixedDialog;
        AutoScaleMode = AutoScaleMode.Dpi;
        StartPosition = FormStartPosition.CenterParent;
        MinimizeBox = false;
        MaximizeBox = false;
        // 468 = the OK/Cancel row (ends 432) + a 12 px margin + the 24 px status strip.
        ClientSize = new Size(660, 468);

        GroupBox daysBox = new()
        {
            Text = "Working days",
            Location = new Point(12, 12),
            Size = new Size(300, 196),
        };
        Controls.Add(daysBox);
        for (int index = 0; index < _orderedDays.Length; index++)
        {
            CheckBox check = new()
            {
                Text = _orderedDays[index].ToString(),
                Location = new Point(14, 24 + (index * 23)),
                Size = new Size(270, 22),
                AccessibleName = _orderedDays[index].ToString(),
            };
            DayOfWeek day = _orderedDays[index];
            check.CheckedChanged += (_, _) =>
            {
                _draft.SetWorkingDay(day, check.Checked);
                RefreshPreview();
            };
            _dayChecks[index] = check;
            daysBox.Controls.Add(check);
        }

        Label daysHint = new()
        {
            Text = "At least one day must be a working day.",
            Location = new Point(12, 212),
            Size = new Size(300, 18),
        };
        Controls.Add(daysHint);

        GroupBox holidaysBox = new()
        {
            Text = "Holidays (non-working dates)",
            Location = new Point(324, 12),
            Size = new Size(324, 222),
        };
        Controls.Add(holidaysBox);

        _holidays.View = View.Details;
        _holidays.FullRowSelect = true;
        _holidays.MultiSelect = true;
        _holidays.HideSelection = false;
        _holidays.Location = new Point(12, 24);
        _holidays.Size = new Size(300, 148);
        _holidays.AccessibleName = "Holiday dates";
        // 120 + 160 + the 17 px vertical scrollbar fills the 300 px client width, so the Details
        // view shows no dead header gutter after the last column.
        _ = _holidays.Columns.Add("Date", 120);
        _ = _holidays.Columns.Add("Day", 160);
        holidaysBox.Controls.Add(_holidays);

        Button add = new()
        {
            Text = "Add date...",
            Location = new Point(12, 180),
            Size = new Size(100, 26),
        };
        add.Click += (_, _) => AddHoliday();
        holidaysBox.Controls.Add(add);

        Button remove = new()
        {
            Text = "Remove",
            Location = new Point(120, 180),
            Size = new Size(84, 26),
        };
        remove.Click += (_, _) => RemoveSelectedHolidays();
        holidaysBox.Controls.Add(remove);

        Button clear = new()
        {
            Text = "Clear all",
            // The row ends at 312, the list's right edge, so the three buttons and the list read
            // as one column instead of stopping short of it.
            Location = new Point(212, 180),
            Size = new Size(100, 26),
        };
        clear.Click += (_, _) =>
        {
            _draft.ClearHolidays();
            RefreshHolidays();
            RefreshPreview();
        };
        holidaysBox.Controls.Add(clear);

        // The hint band ends at 278 and the preview band starts at 286. They used to overlap by
        // 34 px, and because the preview group is added afterwards it painted over the hint's
        // last two lines (live report 2026-12-02).
        Label holidaysHint = new()
        {
            Text = "A holiday on a day that is not a working day is kept but has no effect "
                + "while that day stays non-working.",
            Location = new Point(324, 238),
            Size = new Size(324, 40),
        };
        Controls.Add(holidaysHint);

        GroupBox previewBox = new()
        {
            Text = "Preview",
            Location = new Point(12, 286),
            Size = new Size(636, 86),
        };
        Controls.Add(previewBox);

        // 56 px holds three lines without wrapping: the chart range, when known, plus the two
        // fixed examples. Every line is kept short enough that none can wrap at any DPI, and
        // AutoEllipsis keeps a future longer string from being cut mid glyph the way the old
        // 60 px two-line blob was.
        _preview.Location = new Point(14, 22);
        _preview.Size = new Size(606, 56);
        _preview.AutoEllipsis = true;
        _preview.AccessibleName = "Duration preview";
        previewBox.Controls.Add(_preview);

        Label applies = new()
        {
            Text = "This calendar applies to every Gantt chart sheet in this workbook.",
            Location = new Point(12, 378),
            Size = new Size(636, 18),
        };
        Controls.Add(applies);

        _status.Dock = DockStyle.Bottom;
        _status.Height = 24;
        _status.ForeColor = Color.FromArgb(192, 0, 0);
        _status.TextAlign = ContentAlignment.MiddleLeft;
        _status.AccessibleName = "Validation message";
        _status.AccessibleRole = AccessibleRole.Alert;
        Controls.Add(_status);

        _ok.Text = "OK";
        _ok.DialogResult = DialogResult.OK;
        _ok.Location = new Point(444, 404);
        _ok.Size = new Size(96, 28);
        _ok.Click += (_, _) =>
        {
            if (!TryBuild(out _, out _))
            {
                // Keep the dialog open so the message can be read and corrected.
                DialogResult = DialogResult.None;
            }
        };
        Controls.Add(_ok);

        Button cancel = new()
        {
            Text = "Cancel",
            DialogResult = DialogResult.Cancel,
            Location = new Point(548, 404),
            Size = new Size(96, 28),
        };
        Controls.Add(cancel);

        AcceptButton = _ok;
        CancelButton = cancel;

        ResumeLayout(performLayout: true);
    }

    private void LoadDraft()
    {
        for (int index = 0; index < _orderedDays.Length; index++)
        {
            _dayChecks[index].Checked = _draft.IsWorkingDay(_orderedDays[index]);
        }
    }

    [SuppressMessage(
        "Microsoft.Globalization",
        "CA1303:Do not pass literals as localized parameters",
        Justification = "Dialog UI strings are not localized in this release.")]
    private void AddHoliday()
    {
        using PlotDatePickerForm picker = new(
            "Holiday date",
            DateOnly.FromDateTime(DateTime.Today),
            min: null,
            max: null);

        if (picker.ShowDialog(this) != DialogResult.OK || picker.SelectedDate is not DateOnly date)
        {
            return;
        }

        WorkdayDraftRefusal? refusal = _draft.TryAddHoliday(date);
        if (refusal is not null)
        {
            _status.Text = refusal == WorkdayDraftRefusal.DuplicateHoliday
                ? "That date is already in the holiday list."
                : $"The holiday list may hold at most {WorkingCalendarSettings.MaximumHolidays} dates.";
            return;
        }

        _status.Text = string.Empty;
        RefreshHolidays();
        RefreshPreview();
    }

    private void RemoveSelectedHolidays()
    {
        List<DateOnly> selected =
        [
            .. _holidays.SelectedItems
                .Cast<ListViewItem>()
                .Select(item => (DateOnly)item.Tag!),
        ];

        foreach (DateOnly date in selected)
        {
            _draft.RemoveHoliday(date);
        }

        if (selected.Count > 0)
        {
            _status.Text = string.Empty;
            RefreshHolidays();
            RefreshPreview();
        }
    }

    private void RefreshHolidays()
    {
        _holidays.BeginUpdate();
        try
        {
            _holidays.Items.Clear();
            foreach (DateOnly date in _draft.Holidays)
            {
                bool workingWeekday = _draft.IsWorkingDay(date.DayOfWeek);
                string day = Short(date.DayOfWeek);
                ListViewItem item = new(GanttDateFormatting.Format(date, _dateFormat))
                {
                    Tag = date,
                };
                _ = item.SubItems.Add(workingWeekday ? day : day + " (non-work)");
                if (!workingWeekday)
                {
                    item.ForeColor = Color.Gray;
                }

                _ = _holidays.Items.Add(item);
            }
        }
        finally
        {
            _holidays.EndUpdate();
        }
    }

    [SuppressMessage(
        "Microsoft.Globalization",
        "CA1303:Do not pass literals as localized parameters",
        Justification = "Dialog UI strings are not localized in this release.")]
    private void RefreshPreview()
    {
        // The plan's form contract: an empty working week disables OK, so the rule is visible
        // before the click rather than only as a refusal afterwards. The click guard stays as
        // the belt-and-braces for a draft changed by another route.
        _ok.Enabled = _draft.WorkingDays.Count > 0;
        if (_draft.WorkingDays.Count == 0)
        {
            _preview.BackColor = SystemColors.Control;
            _preview.Text = "No working day is selected, so every duration would read 0 w/d.";
            return;
        }

        WorkingDayCalendar calendar = _draft.ToCalendar();
        DateOnly weekStart = new(2026, 4, 20);
        DateOnly weekEnd = new(2026, 4, 24);
        DateOnly weekendStart = new(2026, 4, 18);
        DateOnly weekendEnd = new(2026, 4, 19);
        int weekWorking = calendar.CountWorkingDays(weekStart, weekEnd);
        int weekendWorking = calendar.CountWorkingDays(weekendStart, weekendEnd);

        // The live table warns a 0 w/d row with the code-owned amber; the preview uses the
        // same fill so the two channels read as one state.
        _preview.BackColor = weekWorking == 0 || weekendWorking == 0
            ? Color.FromArgb((int)GanttCatalogues.WarningFill.ARGB)
            : SystemColors.Control;

        // The chart's own range comes first when the caller knows it, so the pending week is
        // demonstrated on the span the user is actually looking at. Each line is short enough
        // never to wrap inside the fixed band, and a zero count names its reason instead of
        // leaving the amber unexplained.
        List<string> lines = [];
        if (_chartStart is DateOnly chartStart && _chartFinish is DateOnly chartFinish)
        {
            lines.Add("This chart  " + DurationLine(
                chartStart,
                chartFinish,
                calendar.CountWorkingDays(chartStart, chartFinish)));
        }

        lines.Add(DurationLine(weekStart, weekEnd, weekWorking));
        lines.Add(DurationLine(weekendStart, weekendEnd, weekendWorking));
        _preview.Text = string.Join(Environment.NewLine, lines);
    }

    /// <summary>Formats one preview line: the span, then both day counts (R5.25).</summary>
    /// <param name="start">The span's start date.</param>
    /// <param name="end">The span's end date.</param>
    /// <param name="workingDays">The working-day count the draft calendar produces for the span.</param>
    /// <returns>
    /// One line, such as <c>Mon 20/04/2026 - Fri 24/04/2026   5 c/d | 5 w/d</c>, with
    /// <c> - no working day</c> appended when the count is zero.
    /// </returns>
    private string DurationLine(DateOnly start, DateOnly end, int workingDays)
    {
        int calendarDays = end.DayNumber - start.DayNumber + 1;
        string reason = workingDays == 0 ? " - no working day" : string.Empty;

        // The handler conversion needs every operand to be an interpolated string, so the
        // reason is appended after the invariant formatting rather than inside it.
        return string.Create(
                CultureInfo.InvariantCulture,
                $"{Short(start.DayOfWeek)} {GanttDateFormatting.Format(start, _dateFormat)} - "
                    + $"{Short(end.DayOfWeek)} {GanttDateFormatting.Format(end, _dateFormat)}   "
                    + $"{GanttDurationModes.Format(calendarDays, GanttDurationMode.CalendarDays)} | "
                    + $"{GanttDurationModes.Format(workingDays, GanttDurationMode.WorkingDays)}")
            + reason;
    }

    /// <summary>The three-letter day name shared by the holiday list and the preview.</summary>
    /// <param name="day">The day of week.</param>
    /// <returns>The abbreviated day name; the enum name is culture-invariant.</returns>
    private static string Short(DayOfWeek day) => day.ToString()[..3];
}
