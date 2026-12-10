using System.Reflection;
using GanttCreator.Core;

namespace GanttCreator.AddIn.Tests;

/// <summary>
/// The three dialogs that had no test constructing them (audit finding 5).
/// </summary>
/// <remarks>
/// Their decision logic is already tested in Core (<c>ChartTitleEditRequestTests</c>), so these
/// facts pin the dialog surface itself: the accept handler produces the validated request or stays
/// open, the picker applies the bounds the service passes it, and the panel lists the findings it
/// was handed. The handler is invoked by reflection because it is private and the form is never
/// shown; <c>CustomStyleRenameTests</c> already drives the theme dialog the same way.
/// </remarks>
public class DialogSurfaceTests
{
    [Fact]
    public void The_title_dialog_returns_the_validated_request_when_accepted()
    {
        using ChartTitleForm form = new("As-Built", showTitle: true);
        form.CreateControl();

        Accept(form);

        ChartTitleEditRequest? request = form.GetValidatedRequest();
        Assert.NotNull(request);
        Assert.Equal("As-Built", request.Title);
        Assert.True(request.ShowTitle);
        Assert.Equal(DialogResult.OK, form.DialogResult);
    }

    [Fact]
    public void The_title_dialog_stays_open_for_a_blank_title()
    {
        using ChartTitleForm form = new("   ", showTitle: true);
        form.CreateControl();

        Accept(form);

        Assert.Null(form.GetValidatedRequest());
        Assert.Equal(DialogResult.None, form.DialogResult);
    }

    [Fact]
    public void The_date_picker_applies_the_lower_bound_it_was_given()
    {
        DateOnly initial = new(2026, 5, 20);
        DateOnly minimum = new(2026, 5, 1);

        using PlotDatePickerForm form = new("Plot finish", initial, minimum, max: null);

        MonthCalendar calendar = Find<MonthCalendar>(form);
        Assert.Equal(minimum.ToDateTime(TimeOnly.MinValue), calendar.MinDate);
        Assert.Equal(initial.ToDateTime(TimeOnly.MinValue), calendar.SelectionStart);
        Assert.Null(form.SelectedDate);
    }

    [Fact]
    public void The_warnings_panel_lists_the_findings_it_was_given()
    {
        GanttValidationIssue issue = new(
            RowNumber: 4,
            Field: "Finish",
            Code: "FinishBeforeStart",
            Severity: GanttValidationSeverity.Error,
            Message: "Finish is before Start.");

        using WarningsPanelForm form = new(warnings: null, renderedAtUtc: null, currentIssues: [issue]);

        ListView list = Find<ListView>(form);
        Assert.Contains(
            list.Items.Cast<ListViewItem>(),
            item => item.SubItems.Cast<ListViewItem.ListViewSubItem>()
                .Any(sub => sub.Text.Contains("FinishBeforeStart", StringComparison.Ordinal)));
    }

    [Fact]
    public void The_warnings_panel_exposes_its_caption_columns_and_close_button()
    {
        // The form text is the window's accessible name, each ListView column header is the
        // accessible name of the column a screen reader announces, and one Close button is
        // both the accept and the cancel button so Enter and Esc dismiss the read-only panel.
        using WarningsPanelForm form = new(warnings: null, renderedAtUtc: null, currentIssues: null);

        Assert.Equal("Gantt Creator Warnings", form.Text);
        ListView list = Find<ListView>(form);
        Assert.Equal(
            ["Source", "Row / owner", "Code / field", "Message"],
            list.Columns.Cast<ColumnHeader>().Select(column => column.Text));
        Label status = Find<Label>(form);
        Assert.Equal(
            "No successful chart render has been recorded in this session.",
            status.Text);
        Button close = Find<Button>(form);
        Assert.Equal("&Close", close.Text);
        Assert.Same(close, form.AcceptButton);
        Assert.Same(close, form.CancelButton);
    }

    [Fact]
    public void The_title_dialog_exposes_its_caption_labels_and_default_buttons()
    {
        using ChartTitleForm form = new("As-Built", showTitle: true);
        form.CreateControl();

        Assert.Equal("Chart title", form.Text);
        Assert.Contains(FindAll<Label>(form), label => label.Text == "Title");
        Assert.Equal("Show title", Find<CheckBox>(form).Text);
        Button ok = Assert.Single(FindAll<Button>(form), button => button.Text == "OK");
        Button cancel = Assert.Single(FindAll<Button>(form), button => button.Text == "Cancel");
        Assert.Same(ok, form.AcceptButton);
        Assert.Same(cancel, form.CancelButton);
    }

    [Fact]
    public void The_date_picker_exposes_its_caption_as_the_calendar_accessible_name()
    {
        using PlotDatePickerForm form = new(
            "Plot finish",
            new DateOnly(2026, 5, 20),
            min: null,
            max: null);

        MonthCalendar calendar = Find<MonthCalendar>(form);
        Assert.Equal("Plot finish", form.Text);
        Assert.Equal("Plot finish", calendar.AccessibleName);
        Assert.Equal(
            "Choose a date with the arrow keys; Page Up and Page Down change month.",
            calendar.AccessibleDescription);
    }

    /// <summary>Invokes the title dialog's private accept handler, as a click would.</summary>
    /// <param name="form">The dialog under test.</param>
    private static void Accept(ChartTitleForm form)
    {
        MethodInfo? handler = typeof(ChartTitleForm).GetMethod(
            "OkButton_Click",
            BindingFlags.NonPublic | BindingFlags.Instance);
        Assert.NotNull(handler);
        _ = handler.Invoke(form, [null, EventArgs.Empty]);
    }

    /// <summary>Finds the first control of the given type anywhere in the dialog.</summary>
    /// <typeparam name="T">The control type to find.</typeparam>
    /// <param name="root">The dialog to search.</param>
    /// <returns>The control.</returns>
    /// <exception cref="InvalidOperationException">The dialog holds no such control.</exception>
    private static T Find<T>(Control root)
        where T : Control =>
        FindOrDefault<T>(root)
        ?? throw new InvalidOperationException($"The dialog holds no {typeof(T).Name}.");

    private static T? FindOrDefault<T>(Control root)
        where T : Control
    {
        foreach (Control child in root.Controls)
        {
            if (child is T match)
            {
                return match;
            }

            if (FindOrDefault<T>(child) is { } nested)
            {
                return nested;
            }
        }

        return null;
    }

    /// <summary>Finds every control of the given type anywhere in the dialog.</summary>
    /// <typeparam name="T">The control type to find.</typeparam>
    /// <param name="root">The dialog to search.</param>
    /// <returns>The matching controls, in control order.</returns>
    private static List<T> FindAll<T>(Control root)
        where T : Control
    {
        List<T> matches = [];
        foreach (Control child in root.Controls)
        {
            if (child is T match)
            {
                matches.Add(match);
            }

            matches.AddRange(FindAll<T>(child));
        }

        return matches;
    }
}
