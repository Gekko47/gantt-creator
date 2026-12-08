using System.Diagnostics.CodeAnalysis;
using System.Reflection;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;
using GanttCreator.Core;

namespace GanttCreator.AddIn.Tests;

/// <summary>
/// The R5.27 increment-3 Page setup dialog surface: prefill, field enablement, the
/// read-only height readout, and the one-write OK / no-write Cancel contract.
/// </summary>
/// <remarks>
/// The dialog is exercised on an STA thread so WinForms handles exist, exactly as
/// <c>ThemeSettingsFormTests</c> does. The OK handler is invoked by reflection because
/// it is private and the form is never shown.
/// </remarks>
public sealed class PageSetupFormTests
{
    [Fact]
    public void Prefill_shows_the_supplied_request_and_disables_the_inactive_fields()
    {
        RunOnStaThread(() =>
        {
            using PageSetupForm form = new PageSetupForm(
                new PageSetupRequest(SizePresets.A4Landscape.Key, 29.7, "Wide", 2.54))
            {
                HeightText = "21.00",
            };
            form.CreateControl();

            Assert.Equal(1, Find<ComboBox>(form, "sizeCombo").SelectedIndex);
            Assert.Equal(29.7m, Find<NumericUpDown>(form, "widthNumeric").Value);
            Assert.False(Find<NumericUpDown>(form, "widthNumeric").Enabled);
            Assert.Equal((int)GanttPlotMargin.Wide, Find<ComboBox>(form, "marginCombo").SelectedIndex);
            Assert.Equal(2.54m, Find<NumericUpDown>(form, "marginNumeric").Value);
            Assert.False(Find<NumericUpDown>(form, "marginNumeric").Enabled);
            Assert.Equal("21.00 cm", Find<Label>(form, "heightValue").Text);
        });
    }

    /// <summary>
    /// The Size gallery's "Custom size..." item opens the form with Custom selected and
    /// the width field enabled, so the user does not have to pick Custom again.
    /// </summary>
    [Fact]
    public void The_custom_size_prefill_selects_custom_and_enables_the_width()
    {
        RunOnStaThread(() =>
        {
            using PageSetupForm form = new PageSetupForm(
                new PageSetupRequest(SizePresets.A4Portrait.Key, 21.0, "Normal", 1.78),
                section: PageSetupSection.Size,
                selectCustomOnOpen: true);
            form.CreateControl();

            Assert.Equal(PageSetupSection.Size, form.Section);
            Assert.True(form.SelectCustomOnOpen);
            Assert.Equal(SizePresets.All.Count, Find<ComboBox>(form, "sizeCombo").SelectedIndex);
            Assert.True(Find<NumericUpDown>(form, "widthNumeric").Enabled);
            // Only the size section switches to Custom; the stored margin is kept.
            Assert.Equal((int)GanttPlotMargin.Normal, Find<ComboBox>(form, "marginCombo").SelectedIndex);
            Assert.False(Find<ComboBox>(form, "marginCombo").Enabled);
        });
    }

    /// <summary>
    /// The Margin gallery's "Custom margin..." item opens the form on the margin section
    /// with Custom selected and the margin field enabled, while the stored size is kept.
    /// </summary>
    [Fact]
    public void The_custom_margin_prefill_selects_custom_and_enables_the_margin_value()
    {
        RunOnStaThread(() =>
        {
            using PageSetupForm form = new PageSetupForm(
                new PageSetupRequest(SizePresets.A4Portrait.Key, 21.0, "Normal", 1.78),
                section: PageSetupSection.Margin,
                selectCustomOnOpen: true);
            form.CreateControl();

            Assert.Equal(PageSetupSection.Margin, form.Section);
            Assert.True(form.SelectCustomOnOpen);
            Assert.Equal((int)GanttPlotMargin.Custom, Find<ComboBox>(form, "marginCombo").SelectedIndex);
            Assert.True(Find<NumericUpDown>(form, "marginNumeric").Enabled);
            Assert.Equal(1.78m, Find<NumericUpDown>(form, "marginNumeric").Value);
            // Only the margin section switches to Custom; the stored size is kept.
            Assert.Equal(0, Find<ComboBox>(form, "sizeCombo").SelectedIndex);
            Assert.False(Find<NumericUpDown>(form, "widthNumeric").Enabled);
        });
    }

    [Fact]
    public void Custom_size_enables_the_width_and_disables_the_margin()
    {
        RunOnStaThread(() =>
        {
            using PageSetupForm form = new PageSetupForm(
                new PageSetupRequest(SizePresets.CustomKey, 42.0, "Normal", 1.78));
            form.CreateControl();

            Assert.Equal(SizePresets.All.Count, Find<ComboBox>(form, "sizeCombo").SelectedIndex);
            Assert.True(Find<NumericUpDown>(form, "widthNumeric").Enabled);
            Assert.Equal(42.0m, Find<NumericUpDown>(form, "widthNumeric").Value);
            Assert.False(Find<ComboBox>(form, "marginCombo").Enabled);
            Assert.False(Find<NumericUpDown>(form, "marginNumeric").Enabled);
            // Control.Visible is the effective state, which is false on a never-shown
            // form; the hint's text is the state the user sees when it is shown.
            Assert.Equal(
                "A custom size ignores page margins.",
                Find<Label>(form, "marginHint").Text);
        });
    }

    [Fact]
    public void Custom_margin_enables_the_margin_value()
    {
        RunOnStaThread(() =>
        {
            using PageSetupForm form = new PageSetupForm(
                new PageSetupRequest(SizePresets.A4Portrait.Key, 21.0, "Custom", 1.5));
            form.CreateControl();

            Assert.True(Find<NumericUpDown>(form, "marginNumeric").Enabled);
            Assert.Equal(1.5m, Find<NumericUpDown>(form, "marginNumeric").Value);
        });
    }

    [Fact]
    public void Ok_writes_once_and_closes_with_the_validated_request()
    {
        RunOnStaThread(() =>
        {
            var writes = 0;
            PageSetupRequest? received = null;
            using PageSetupForm form = new PageSetupForm(
                new PageSetupRequest(SizePresets.A4Portrait.Key, 21.0, "Normal", 1.78),
                request =>
                {
                    writes++;
                    received = request;
                    return true;
                });
            form.CreateControl();

            InvokeOk(form);

            Assert.Equal(1, writes);
            Assert.NotNull(received);
            Assert.Equal(SizePresets.A4Portrait.Key, received.SizeKey);
            Assert.Equal(DialogResult.OK, form.DialogResult);
            Assert.True(form.WroteRequest);
            Assert.NotNull(form.GetValidatedRequest());
        });
    }

    [Fact]
    public void Cancel_writes_nothing_and_reports_no_request()
    {
        RunOnStaThread(() =>
        {
            var writes = 0;
            using PageSetupForm form = new PageSetupForm(
                new PageSetupRequest(SizePresets.A4Portrait.Key, 21.0, "Normal", 1.78),
                _ =>
                {
                    writes++;
                    return true;
                });
            form.CreateControl();

            Assert.Equal(DialogResult.Cancel, Find<Button>(form, "cancelButton").DialogResult);
            Assert.Equal(0, writes);
            Assert.Null(form.GetValidatedRequest());
            Assert.False(form.WroteRequest);
        });
    }

    [Fact]
    public void SetValidatedRequestForTesting_round_trips_the_request()
    {
        RunOnStaThread(() =>
        {
            PageSetupRequest request = new(SizePresets.CustomKey, 33.0, "Narrow", 0.635);
            using PageSetupForm form = new PageSetupForm(
                new PageSetupRequest(SizePresets.A4Portrait.Key, 21.0, "Normal", 1.78));
            form.CreateControl();

            form.SetValidatedRequestForTesting(request);

            Assert.Same(request, form.GetValidatedRequest());
        });
    }

    [Fact]
    public void Height_is_a_read_only_readout_with_no_editable_control()
    {
        RunOnStaThread(() =>
        {
            using PageSetupForm form = new PageSetupForm(
                new PageSetupRequest(SizePresets.A4Portrait.Key, 21.0, "Normal", 1.78))
            {
                HeightText = "24.50",
            };
            form.CreateControl();

            Assert.Equal("24.50 cm", Find<Label>(form, "heightValue").Text);
            Assert.DoesNotContain(
                FindAll<NumericUpDown>(form),
                control => control.Name.Contains("height", StringComparison.OrdinalIgnoreCase));
            Assert.DoesNotContain(
                FindAll<TextBox>(form),
                control => control.Name.Contains("height", StringComparison.OrdinalIgnoreCase));
        });
    }

    [SuppressMessage("Design", "CA1031: Do not catch general exception types",
        Justification = "Any STA-thread exception must be marshaled back to the test thread and is rethrown via the task.")]
    private static void RunOnStaThread(Action action)
    {
        var tcs = new TaskCompletionSource();
        var thread = new Thread(() =>
        {
            try
            {
                action();
                tcs.SetResult();
            }
            catch (Exception ex)
            {
                tcs.SetException(ex);
            }
        }) { IsBackground = true };
        thread.SetApartmentState(ApartmentState.STA);
        thread.Start();
        thread.Join(TimeSpan.FromSeconds(10));
        tcs.Task.GetAwaiter().GetResult();
    }

    private static void InvokeOk(PageSetupForm form)
    {
        MethodInfo? handler = typeof(PageSetupForm).GetMethod(
            "OkButton_Click",
            BindingFlags.NonPublic | BindingFlags.Instance);
        Assert.NotNull(handler);
        _ = handler.Invoke(form, [null, EventArgs.Empty]);
    }

    private static T Find<T>(Control root, string name)
        where T : Control =>
        FindAll<T>(root).Single(control => control.Name == name);

    private static IEnumerable<T> FindAll<T>(Control root)
        where T : Control
    {
        foreach (Control child in root.Controls)
        {
            if (child is T match)
            {
                yield return match;
            }

            foreach (T nested in FindAll<T>(child))
            {
                yield return nested;
            }
        }
    }
}
