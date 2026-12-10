using System.Diagnostics.CodeAnalysis;

namespace GanttCreator.AddIn;

/// <summary>
/// The modeless progress affordance for one long PNG export (R9.1): one message
/// line and one Cancel button. It holds no workbook state and never touches COM.
/// </summary>
/// <remarks>
/// <para>
/// The form is shown with <see cref="Form.Show"/>; <c>ShowDialog</c> is
/// forbidden because a modal loop would starve the continuation chain that keeps
/// Excel's message loop responsive. <c>ControlBox</c> is off so the only
/// ways out are the Cancel button and the command closing the form on completion;
/// closing via the window chrome would bypass the cancel flag.
/// </para>
/// <para>
/// <b>Cancel is a flag, not an interrupt.</b> The click handler sets a volatile
/// flag; the export's budget reads it at its next checkpoint. Both run on the
/// Excel STA, so the volatile write/read is a barrier, not a cross-thread claim.
/// </para>
/// </remarks>
internal sealed class ExportProgressForm : Form, IExportProgressView
{
    private volatile bool _cancelRequested;

    /// <summary>Creates the form; it is not shown until <see cref="Form.Show"/>.</summary>
    [SuppressMessage(
        "Microsoft.Globalization",
        "CA1303:Do not pass literals as localized parameters",
        Justification = "Dialog UI strings are not localized in this release.")]
    public ExportProgressForm()
    {
        Text = "Exporting PNG";
        FormBorderStyle = FormBorderStyle.FixedDialog;
        StartPosition = FormStartPosition.CenterScreen;
        ControlBox = false;
        MaximizeBox = false;
        MinimizeBox = false;
        ShowInTaskbar = false;
        ClientSize = new Size(336, 96);

        Label message = new()
        {
            Text = "Rendering the chart. Press Cancel to stop.",
            AutoSize = false,
            Location = new Point(16, 18),
            Size = new Size(304, 24),
        };

        Button cancel = new()
        {
            Text = "Cancel",
            DialogResult = DialogResult.Cancel,
            Location = new Point(232, 56),
            Size = new Size(88, 28),
        };
        cancel.Click += (_, _) => _cancelRequested = true;

        Controls.Add(message);
        Controls.Add(cancel);
    }

    /// <inheritdoc />
    public bool CancelRequested => _cancelRequested;
}
