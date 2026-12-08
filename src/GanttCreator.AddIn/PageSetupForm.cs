using System.ComponentModel;
using System.Diagnostics.CodeAnalysis;
using GanttCreator.Core;

namespace GanttCreator.AddIn;

/// <summary>
/// WinForms modal dialog for the four page-layout fields (R5.27 increment 3).
/// </summary>
/// <remarks>
/// <para>
/// The dialog follows the <see cref="ThemeSettingsForm"/> idiom: it validates before
/// closing, performs its own write through an injected delegate when one is supplied,
/// exposes the validated request and a test-only setter, and lets the service report a
/// refused write through the writer's existing sentence.
/// </para>
/// <para>
/// The measured height is a read-only projection: the service supplies its text and the
/// dialog never writes it. The custom margin numeric is disabled while the size is
/// <c>Custom</c> because a custom size ignores page margins, and that state is stated in
/// a visible hint rather than leaving a silently disabled field.
/// </para>
/// </remarks>
internal sealed class PageSetupForm : Form
{
    private readonly Func<PageSetupRequest, bool>? _write;
    private readonly ComboBox _sizeCombo = new()
    {
        Name = "sizeCombo",
        DropDownStyle = ComboBoxStyle.DropDownList,
        Location = new Point(150, 12),
        Size = new Size(230, 23),
    };

    private readonly NumericUpDown _widthNumeric = new()
    {
        Name = "widthNumeric",
        Location = new Point(150, 44),
        Size = new Size(110, 23),
        DecimalPlaces = 2,
        Minimum = (decimal)CustomSizeCm.MinimumCm,
        Maximum = (decimal)CustomSizeCm.MaximumCm,
        Increment = 0.5m,
    };

    private readonly ComboBox _marginCombo = new()
    {
        Name = "marginCombo",
        DropDownStyle = ComboBoxStyle.DropDownList,
        Location = new Point(150, 76),
        Size = new Size(230, 23),
    };

    private readonly NumericUpDown _marginNumeric = new()
    {
        Name = "marginNumeric",
        Location = new Point(150, 108),
        Size = new Size(110, 23),
        DecimalPlaces = 2,
        Minimum = (decimal)GanttPlotMargins.MinimumCustomCm,
        Maximum = (decimal)GanttPlotMargins.MaximumCustomCm,
        Increment = 0.1m,
    };

    private readonly Label _marginHint = new()
    {
        Name = "marginHint",
        Location = new Point(12, 140),
        AutoSize = true,
        ForeColor = SystemColors.GrayText,
        Text = "A custom size ignores page margins.",
        Visible = false,
    };

    private readonly Label _heightValueLabel = new()
    {
        Name = "heightValue",
        Location = new Point(150, 166),
        AutoSize = true,
    };

    private readonly Label _warningLabel = new()
    {
        Name = "warningLabel",
        Location = new Point(12, 198),
        Size = new Size(368, 34),
        ForeColor = Color.FromArgb(192, 0, 0),
        TextAlign = ContentAlignment.MiddleLeft,
        Visible = false,
    };

    private readonly Button _okButton = new()
    {
        Name = "okButton",
        Text = "OK",
        DialogResult = DialogResult.OK,
        AutoSize = true,
    };

    private readonly Button _cancelButton = new()
    {
        Name = "cancelButton",
        Text = "Cancel",
        DialogResult = DialogResult.Cancel,
        AutoSize = true,
    };

    private PageSetupRequest? _validatedRequest;

    /// <summary>
    /// Initializes the dialog with the current page-layout values.
    /// </summary>
    /// <param name="request">The prefill built from the stored settings.</param>
    /// <param name="write">
    /// The write OK performs, or null to leave the validated request to the caller.
    /// The delegate returns false for a refused write; the dialog closes either way
    /// and the service reports the refusal through its existing writer sentence.
    /// </param>
    /// <param name="section">The section the dialog opens on.</param>
    /// <param name="selectCustomOnOpen">
    /// Whether that section opens on its <c>Custom</c> row. The two gallery Custom items
    /// pass true; the two primaries pass false and keep the stored state.
    /// </param>
    internal PageSetupForm(
        PageSetupRequest request,
        Func<PageSetupRequest, bool>? write = null,
        PageSetupSection section = PageSetupSection.Size,
        bool selectCustomOnOpen = false)
    {
        ArgumentNullException.ThrowIfNull(request);

        _write = write;
        InitialRequest = request;
        Section = section;
        SelectCustomOnOpen = selectCustomOnOpen;
        InitializeComponent();
        PopulateFromRequest(request);
    }

    /// <summary>
    /// Gets the prefill request the dialog was constructed with.
    /// </summary>
    /// <remarks>
    /// Exposed so the service's prefill projection can be asserted without reading
    /// WinForms controls: the form shows exactly this request, and the request's
    /// production construction is the snapshot projection.
    /// </remarks>
    internal PageSetupRequest InitialRequest { get; }

    /// <summary>Gets the section the dialog was opened on.</summary>
    [DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)]
    internal PageSetupSection Section { get; }

    /// <summary>Gets whether the dialog opened with the section's Custom row selected.</summary>
    internal bool SelectCustomOnOpen { get; }

    /// <summary>
    /// Gets or initializes the read-only measured-height text the service supplies.
    /// </summary>
    /// <remarks>
    /// The height is a measurement cache, never an input, so it is displayed and never
    /// written by the dialog. The setter updates the label immediately because the
    /// service sets it in an object initializer and the dialog may never be shown by a
    /// test.
    /// </remarks>
    [DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)]
    internal string HeightText
    {
        get => _heightValueLabel.Tag as string ?? string.Empty;
        init
        {
            _heightValueLabel.Tag = value ?? string.Empty;
            _heightValueLabel.Text = string.IsNullOrWhiteSpace(value)
                ? "Not measured"
                : value + " cm";
        }
    }

    /// <summary>
    /// Gets the validated request if the user clicked OK, or null if cancelled or invalid.
    /// </summary>
    internal PageSetupRequest? GetValidatedRequest() => _validatedRequest;

    /// <summary>
    /// Gets whether the dialog performed the write itself.
    /// </summary>
    /// <remarks>
    /// The service uses this to write the request exactly once, whichever side owns the
    /// write, exactly as <see cref="ThemeSettingsForm.WroteRequest"/> does.
    /// </remarks>
    internal bool WroteRequest { get; private set; }

    /// <summary>
    /// Test hook: sets the validated request without running the dialog's OK handler, so
    /// the service can be driven without a UI thread.
    /// </summary>
    /// <param name="request">The request to report as validated, or null.</param>
    internal void SetValidatedRequestForTesting(PageSetupRequest? request) => _validatedRequest = request;

    protected override void OnLoad(EventArgs e)
    {
        base.OnLoad(e);
        _ = Section == PageSetupSection.Margin && _marginCombo.Enabled
            ? _marginCombo.Focus()
            : _sizeCombo.Focus();
    }

    protected override void Dispose(bool disposing)
    {
        if (disposing)
        {
            _sizeCombo.Dispose();
            _widthNumeric.Dispose();
            _marginCombo.Dispose();
            _marginNumeric.Dispose();
            _marginHint.Dispose();
            _heightValueLabel.Dispose();
            _warningLabel.Dispose();
            _cancelButton.Dispose();
            _okButton.Dispose();
        }

        base.Dispose(disposing);
    }

    [SuppressMessage("Microsoft.Globalization", "CA1303:Do not pass literals as localized parameters",
        Justification = "Dialog UI strings are not localized in this release.")]
    private void InitializeComponent()
    {
        Text = "Page setup";
        FormBorderStyle = FormBorderStyle.FixedDialog;
        MaximizeBox = false;
        MinimizeBox = false;
        StartPosition = FormStartPosition.CenterParent;
        ClientSize = new Size(392, 280);
        AutoScaleMode = AutoScaleMode.Dpi;
        Font = SystemFonts.MessageBoxFont;

        Controls.Add(CreateCaption("Output size", 16));
        Controls.Add(_sizeCombo);
        Controls.Add(CreateCaption("Custom width (cm)", 48));
        Controls.Add(_widthNumeric);
        Controls.Add(CreateCaption("Page margin", 80));
        Controls.Add(_marginCombo);
        Controls.Add(CreateCaption("Custom margin (cm)", 112));
        Controls.Add(_marginNumeric);
        Controls.Add(_marginHint);
        Controls.Add(CreateCaption("Measured height", 166));
        Controls.Add(_heightValueLabel);
        Controls.Add(_warningLabel);

        FlowLayoutPanel buttonPanel = new()
        {
            Dock = DockStyle.Bottom,
            Height = 40,
            FlowDirection = FlowDirection.RightToLeft,
            Padding = new Padding(6),
        };
        buttonPanel.Controls.Add(_okButton);
        buttonPanel.Controls.Add(_cancelButton);
        Controls.Add(buttonPanel);

        AcceptButton = _okButton;
        CancelButton = _cancelButton;
        _okButton.Click += OkButton_Click;
        _sizeCombo.SelectedIndexChanged += FieldChanged;
        _marginCombo.SelectedIndexChanged += FieldChanged;
    }

    private static Label CreateCaption(string text, int top) => new()
    {
        Text = text,
        Location = new Point(12, top),
        AutoSize = true,
    };

    private void PopulateFromRequest(PageSetupRequest request)
    {
        foreach (SizePreset preset in SizePresets.All)
        {
            _ = _sizeCombo.Items.Add(preset.DisplayName);
        }

        _ = _sizeCombo.Items.Add("Custom");
        _sizeCombo.SelectedIndex =
            SelectCustomOnOpen && Section == PageSetupSection.Size
                ? SizePresets.All.Count
                : SizeIndexForKey(request.SizeKey);
        _widthNumeric.Value = ClampToNumeric(
            request.WidthCm,
            _widthNumeric,
            CustomSizeCm.DefaultWidthCm);

        _ = _marginCombo.Items.Add(nameof(GanttPlotMargin.Narrow));
        _ = _marginCombo.Items.Add(nameof(GanttPlotMargin.Normal));
        _ = _marginCombo.Items.Add(nameof(GanttPlotMargin.Wide));
        _ = _marginCombo.Items.Add(nameof(GanttPlotMargin.Custom));
        _marginCombo.SelectedIndex =
            SelectCustomOnOpen && Section == PageSetupSection.Margin
                ? (int)GanttPlotMargin.Custom
                : GanttPlotMargins.TryParse(request.MarginKey, out GanttPlotMargin margin)
                    ? (int)margin
                    : (int)GanttPlotMargins.Default;
        _marginNumeric.Value = ClampToNumeric(
            request.MarginCm,
            _marginNumeric,
            GanttPlotMargins.DefaultCustomCm);

        UpdateEnabledState();
    }

    private static int SizeIndexForKey(string? key)
    {
        for (int index = 0; index < SizePresets.All.Count; index++)
        {
            if (string.Equals(SizePresets.All[index].Key, key, StringComparison.Ordinal))
            {
                return index;
            }
        }

        return string.Equals(key, SizePresets.CustomKey, StringComparison.Ordinal)
            ? SizePresets.All.Count
            : 0;
    }

    private static decimal ClampToNumeric(double value, NumericUpDown control, double fallback)
    {
        double lower = (double)control.Minimum;
        double upper = (double)control.Maximum;
        double bounded = double.IsFinite(value)
            ? Math.Clamp(value, lower, upper)
            : fallback;
        return (decimal)Math.Clamp(bounded, lower, upper);
    }

    private void FieldChanged(object? sender, EventArgs e) => UpdateEnabledState();

    private void UpdateEnabledState()
    {
        bool customSize = _sizeCombo.SelectedIndex >= SizePresets.All.Count;
        _widthNumeric.Enabled = customSize;
        _marginCombo.Enabled = !customSize;

        bool customMargin = _marginCombo.SelectedIndex == (int)GanttPlotMargin.Custom;
        _marginNumeric.Enabled = !customSize && customMargin;
        _marginHint.Visible = customSize;
    }

    private string SelectedSizeKey() =>
        _sizeCombo.SelectedIndex >= 0 && _sizeCombo.SelectedIndex < SizePresets.All.Count
            ? SizePresets.All[_sizeCombo.SelectedIndex].Key
            : SizePresets.CustomKey;

    private void OkButton_Click(object? sender, EventArgs e)
    {
        PageSetupRequest candidate = new(
            SelectedSizeKey(),
            (double)_widthNumeric.Value,
            _marginCombo.SelectedItem as string ?? string.Empty,
            (double)_marginNumeric.Value);

        if (!PageSetupRequest.TryValidate(candidate, out PageSetupRequest? normalised, out string? message)
            || normalised is null)
        {
            _warningLabel.Text = message ?? "Invalid page setup.";
            _warningLabel.Visible = true;
            DialogResult = DialogResult.None;
            return;
        }

        _validatedRequest = normalised;
        if (_write is { } write)
        {
            // One write per OK. The dialog closes even when the write is refused,
            // because TryWriteSettings has already shown the existing sentence and
            // written the technical record; the service's seam returns that refusal.
            WroteRequest = true;
            _ = write(normalised);
        }

        DialogResult = DialogResult.OK;
    }
}
