using System.Globalization;
using System.Windows.Forms;
using ExcelDna.Integration.CustomUI;
using GanttCreator.Core;
using GanttCreator.Core.Scene;
using GanttCreator.Office;
using Moq;

namespace GanttCreator.AddIn.Tests;

/// <summary>
/// The R5.27 increment-3 Page setup command: request validation, the single-write
/// apply path, the refusal restore, and the dialog seam the command tests drive
/// without a UI thread.
/// </summary>
/// <remarks>
/// The dialog seam mirrors <c>ShowThemeSettingsDialog</c>: the service constructs the
/// form but the test subclass substitutes the modal result, so no message loop runs.
/// The form's own wiring is covered by <see cref="PageSetupFormTests"/>.
/// </remarks>
[Collection("diagnostics-service")]
public sealed class PageSetupCommandTests : IDisposable
{
    public PageSetupCommandTests() => RibbonStateService.Reset();

    public void Dispose()
    {
        RibbonStateService.Reset();
        GC.SuppressFinalize(this);
    }

    [Fact]
    public void TryValidate_accepts_and_normalises_a_fixed_preset()
    {
        PageSetupRequest request = new(" A4Landscape ", 29.7, "Wide", 2.54);

        Assert.True(PageSetupRequest.TryValidate(request, out PageSetupRequest? normalised, out string? message));
        Assert.Null(message);
        Assert.NotNull(normalised);
        Assert.Equal(SizePresets.A4Landscape.Key, normalised.SizeKey);
        Assert.Equal("Wide", normalised.MarginKey);
        Assert.Equal(2.54, normalised.MarginCm, 3);
    }

    [Fact]
    public void TryValidate_refuses_an_unknown_size_key_with_a_message()
    {
        PageSetupRequest request = new("A3", 29.7, "Normal", 1.78);

        Assert.False(PageSetupRequest.TryValidate(request, out PageSetupRequest? normalised, out string? message));
        Assert.Null(normalised);
        Assert.NotNull(message);
        Assert.Contains("A3", message, StringComparison.Ordinal);
    }

    [Fact]
    public void TryValidate_refuses_an_unknown_margin_key_with_a_message()
    {
        PageSetupRequest request = new(SizePresets.A4Portrait.Key, 21.0, "ExtraWide", 1.78);

        Assert.False(PageSetupRequest.TryValidate(request, out PageSetupRequest? normalised, out string? message));
        Assert.Null(normalised);
        Assert.NotNull(message);
        Assert.Contains("ExtraWide", message, StringComparison.Ordinal);
    }

    [Fact]
    public void TryValidate_refuses_a_non_finite_width_or_margin()
    {
        Assert.False(PageSetupRequest.TryValidate(
            new(SizePresets.A4Portrait.Key, double.NaN, "Normal", 1.78),
            out _,
            out string? widthMessage));
        Assert.NotNull(widthMessage);

        Assert.False(PageSetupRequest.TryValidate(
            new(SizePresets.A4Portrait.Key, 21.0, "Custom", double.PositiveInfinity),
            out _,
            out string? marginMessage));
        Assert.NotNull(marginMessage);
    }

    [Fact]
    public void TryValidate_clamps_finite_out_of_band_values()
    {
        PageSetupRequest request = new(SizePresets.CustomKey, 500.0, "Normal", 50.0);

        Assert.True(PageSetupRequest.TryValidate(request, out PageSetupRequest? normalised, out _));
        Assert.NotNull(normalised);
        Assert.Equal(CustomSizeCm.MaximumCm, normalised.WidthCm, 3);
        Assert.Equal(GanttPlotMargins.MaximumCustomCm, normalised.MarginCm, 3);
    }

    [Fact]
    public void ApplyPageSetup_refuses_an_unknown_key_without_a_write()
    {
        var service = new RibbonStateService();
        var writer = WriterMock(ConfigWriteOutcome.Ok(), _ => { });
        service.SetCatalogueWriter(writer.Object);

        Assert.False(service.ApplyPageSetup(new PageSetupRequest("A3", 29.7, "Normal", 1.78)));

        writer.Verify(
            candidate => candidate.WriteSettings(It.IsAny<IReadOnlyDictionary<string, string>>()),
            Times.Never);
        Assert.Null(service.GetPreset());
    }

    [Fact]
    public void ApplyPageSetup_custom_size_constructs_the_custom_preset_and_writes_once()
    {
        var service = new RibbonStateService();
        service.SetCatalogueWriter(null);
        service.SetMargin(GanttPlotMargin.Wide);

        Dictionary<string, string>? written = null;
        var writer = WriterMock(
            ConfigWriteOutcome.Ok(),
            values => written = new Dictionary<string, string>(values, StringComparer.Ordinal));
        service.SetCatalogueWriter(writer.Object);

        Assert.True(service.ApplyPageSetup(
            new PageSetupRequest(SizePresets.CustomKey, 40.0, "Narrow", 2.5)));

        Assert.True(SizePresets.IsCustom(service.GetPreset()));
        Assert.True(service.IsCustomSize());
        Assert.Equal(40.0, service.GetSizeWidthCm(), 3);
        Assert.NotNull(written);
        Assert.Equal("Custom", written["SizePreset"]);
        Assert.Equal(
            40.0,
            double.Parse(written["SizeWidthCm"], CultureInfo.InvariantCulture),
            3);
        // A custom size ignores page margins, so the stored margin pair survives the
        // request untouched.
        Assert.Equal("Wide", written["Margin"]);
        Assert.Equal(GanttPlotMargins.DefaultCustomCm, service.GetMarginCm(), 3);
        writer.Verify(
            candidate => candidate.WriteSettings(It.IsAny<IReadOnlyDictionary<string, string>>()),
            Times.Once);
    }

    [Fact]
    public void ApplyPageSetup_fixed_preset_keeps_the_custom_width_cache()
    {
        var service = new RibbonStateService();
        service.SetCatalogueWriter(null);
        service.SetCustomSizeMode();
        service.SetSizeWidthCm(42.0);

        Dictionary<string, string>? written = null;
        var writer = WriterMock(
            ConfigWriteOutcome.Ok(),
            values => written = new Dictionary<string, string>(values, StringComparer.Ordinal));
        service.SetCatalogueWriter(writer.Object);

        Assert.True(service.ApplyPageSetup(
            new PageSetupRequest(SizePresets.A4Landscape.Key, 42.0, "Narrow", 0.635)));

        Assert.Equal(SizePresets.A4Landscape, service.GetPreset());
        Assert.False(service.IsCustomSize());
        Assert.NotNull(written);
        Assert.Equal(
            42.0,
            double.Parse(written["SizeWidthCm"], CultureInfo.InvariantCulture),
            3);
        Assert.Equal("Narrow", written["Margin"]);
        Assert.Equal(0.635, service.GetMarginCm(), 3);
    }

    /// <summary>
    /// The end-to-end custom-margin write: one OK with <c>MarginKey = Custom</c> writes
    /// exactly once, carries the validated (clamped) centimetres, and stores the
    /// <c>Custom</c> margin preset.
    /// </summary>
    [Fact]
    public void ApplyPageSetup_custom_margin_writes_once_with_the_clamped_centimetres()
    {
        var service = new RibbonStateService();
        service.SetCatalogueWriter(null);

        Dictionary<string, string>? written = null;
        var writer = WriterMock(
            ConfigWriteOutcome.Ok(),
            values => written = new Dictionary<string, string>(values, StringComparer.Ordinal));
        service.SetCatalogueWriter(writer.Object);

        Assert.True(service.ApplyPageSetup(
            new PageSetupRequest(SizePresets.A4Portrait.Key, 21.0, "Custom", 50.0)));

        Assert.Equal(GanttPlotMargin.Custom, service.GetMargin());
        Assert.Equal(GanttPlotMargins.MaximumCustomCm, service.GetMarginCm(), 3);
        Assert.NotNull(written);
        Assert.Equal("Custom", written["Margin"]);
        Assert.Equal(
            GanttPlotMargins.MaximumCustomCm,
            double.Parse(written["MarginCm"], CultureInfo.InvariantCulture),
            3);
        writer.Verify(
            candidate => candidate.WriteSettings(It.IsAny<IReadOnlyDictionary<string, string>>()),
            Times.Once);
    }

    [Fact]
    public void ApplyPageSetup_custom_width_uses_the_measured_workable_minimum()
    {
        var service = new RibbonStateService();
        service.SetCatalogueWriter(null);
        // MeasurePlot needs a preset to measure against; a real workbook always names
        // one, and the Custom request replaces it.
        service.SetPreset(SizePresets.A4Portrait);
        PanelCellGrid grid = PanelCellGrid.TryCreate(
            [new PanelColumn("Task", 300.0)],
            [12.0],
            12.0,
            []).Grid ?? throw new InvalidOperationException("Fixture grid should be valid.");
        service.SetPanelGridMeasurementPort(new FakePanelGridMeasurementPort(grid));

        Assert.True(service.ApplyPageSetup(
            new PageSetupRequest(SizePresets.CustomKey, CustomSizeCm.MinimumCm, "Normal", 1.78)));

        Assert.True(
            service.GetSizeWidthCm() > CustomSizeCm.MinimumCm,
            "The workable minimum must raise a width that leaves no readable plot.");
    }

    /// <summary>
    /// The custom-width clamp is computed from the candidate Custom state, so a page
    /// margin that a custom size ignores cannot inflate the minimum. The requested width
    /// sits above the true custom minimum and below the margin-inflated one; it must land
    /// unchanged, and exactly one measurement is taken.
    /// </summary>
    [Fact]
    public void ApplyPageSetup_custom_width_clamp_ignores_the_page_margin_and_measures_once()
    {
        var service = new RibbonStateService();
        service.SetCatalogueWriter(null);
        service.SetPreset(SizePresets.A4Portrait);
        service.SetMargin(GanttPlotMargin.Normal);
        service.SetMarginCm(GanttPlotMargins.DefaultCustomCm);

        PanelCellGrid grid = PanelCellGrid.TryCreate(
            [new PanelColumn("Task", 300.0)],
            [12.0],
            12.0,
            []).Grid ?? throw new InvalidOperationException("Fixture grid should be valid.");
        var port = new FakePanelGridMeasurementPort(grid);
        service.SetPanelGridMeasurementPort(port);

        double trueMinimumPt = grid.PanelRightPt
            + GanttSheetLayout.LivePlotOriginInsetPt
            + GanttCatalogues.MetricDefault("ChartOuterPaddingPt")
            + PlotGeometryResolver.MinimumPlotWidthPt;
        double trueMinimumCm = trueMinimumPt / (10.0 * SizePresets.PointsPerMillimetre);
        double marginInflationCm = 2.0
            * GanttPlotMargins.MarginPt(GanttPlotMargin.Normal, GanttPlotMargins.DefaultCustomCm)
            / (10.0 * SizePresets.PointsPerMillimetre);
        double requestedCm = trueMinimumCm + (marginInflationCm / 2.0);

        // The discriminator: a pre-transition clamp would read the inflated minimum.
        Assert.True(requestedCm > trueMinimumCm);
        Assert.True(requestedCm < trueMinimumCm + marginInflationCm);

        Assert.True(service.ApplyPageSetup(
            new PageSetupRequest(
                SizePresets.CustomKey,
                requestedCm,
                "Normal",
                GanttPlotMargins.DefaultCustomCm)));

        Assert.Equal(1, port.Calls);
        Assert.Equal(requestedCm, service.GetSizeWidthCm(), 3);
    }

    [Fact]
    public void ApplyPageSetup_refused_write_restores_the_snapshot()
    {
        var service = new RibbonStateService();
        service.SetCatalogueWriter(null);
        service.SetCustomSizeMode();
        service.SetSizeWidthCm(42.0);

        var ribbon = new Mock<IRibbonUI>();
        service.SetRibbon(ribbon.Object);
        List<string> presented = [];
        // A layout refusal is the NON-MODAL status-bar warning, not the error dialog:
        // TryWriteSettings calls PresentWarning, so the warning presenter is the seam.
        service.SetWarningPresenter(presented.Add);

        var writer = WriterMock(ConfigWriteOutcome.Refused(ConfigWriteRefusalReason.HostRejected), _ => { });
        service.SetCatalogueWriter(writer.Object);

        Assert.False(service.ApplyPageSetup(
            new PageSetupRequest(SizePresets.CustomKey, 50.0, "Normal", 1.78)));

        // The snapshot is restored: 42, not the attempted 50, and the preset/margin
        // pair is unchanged.
        Assert.True(service.IsCustomSize());
        Assert.Equal(42.0, service.GetSizeWidthCm(), 3);
        Assert.Equal(GanttPlotMargins.Default, service.GetMargin());
        Assert.Single(presented);
        Assert.Contains("The plot settings could not be saved.", presented[0], StringComparison.Ordinal);
        writer.Verify(
            candidate => candidate.WriteSettings(It.IsAny<IReadOnlyDictionary<string, string>>()),
            Times.Once);
        Assert.Contains(ribbon.Invocations, invocation => invocation.Method.Name == nameof(IRibbonUI.Invalidate));
    }

    [Fact]
    public void ShowPageSetupDialog_prefills_the_form_from_the_snapshot()
    {
        var service = new StubPageSetupDialogStateService(DialogResult.Cancel);
        service.SetCatalogueWriter(null);
        service.SetPreset(SizePresets.Presentation16x9);
        service.SetMargin(GanttPlotMargin.Custom);
        service.SetMarginCm(2.5);

        Assert.False(service.ShowPageSetupDialog(PageSetupSection.Margin));

        PageSetupRequest? prefill = service.PrefilledRequest;
        Assert.NotNull(prefill);
        Assert.Equal(SizePresets.Presentation16x9.Key, prefill.SizeKey);
        Assert.Equal(
            SizePresets.Presentation16x9.WidthPt / (10.0 * SizePresets.PointsPerMillimetre),
            prefill.WidthCm,
            3);
        Assert.Equal(nameof(GanttPlotMargin.Custom), prefill.MarginKey);
        Assert.Equal(2.5, prefill.MarginCm, 3);
        Assert.Equal(PageSetupSection.Margin, service.OpenedSection);
    }

    [Fact]
    public void ShowPageSetupDialog_ok_writes_exactly_once()
    {
        var service = new StubPageSetupDialogStateService(DialogResult.OK)
        {
            RequestToReturn = new PageSetupRequest(SizePresets.CustomKey, 35.0, "Normal", 1.78),
        };
        var writer = WriterMock(ConfigWriteOutcome.Ok(), _ => { });
        service.SetCatalogueWriter(writer.Object);

        Assert.True(service.ShowPageSetupDialog(PageSetupSection.Margin));

        Assert.Equal(PageSetupSection.Margin, service.OpenedSection);
        Assert.True(SizePresets.IsCustom(service.GetPreset()));
        Assert.Equal(35.0, service.GetSizeWidthCm(), 3);
        writer.Verify(
            candidate => candidate.WriteSettings(It.IsAny<IReadOnlyDictionary<string, string>>()),
            Times.Once);
    }

    [Fact]
    public void ShowPageSetupDialog_cancel_mutates_nothing_and_writes_nothing()
    {
        var service = new StubPageSetupDialogStateService(DialogResult.Cancel);
        var writer = WriterMock(ConfigWriteOutcome.Ok(), _ => { });
        service.SetCatalogueWriter(writer.Object);

        Assert.False(service.ShowPageSetupDialog());

        Assert.Null(service.GetPreset());
        Assert.Equal(GanttPlotMargins.Default, service.GetMargin());
        writer.Verify(
            candidate => candidate.WriteSettings(It.IsAny<IReadOnlyDictionary<string, string>>()),
            Times.Never);
    }

    [Fact]
    public void ShowPageSetupDialog_refused_write_returns_false_and_restores()
    {
        var service = new StubPageSetupDialogStateService(DialogResult.OK)
        {
            RequestToReturn = new PageSetupRequest(SizePresets.CustomKey, 50.0, "Normal", 1.78),
        };
        service.SetCatalogueWriter(null);
        service.SetCustomSizeMode();
        service.SetSizeWidthCm(42.0);

        List<string> presented = [];
        service.SetWarningPresenter(presented.Add);
        var writer = WriterMock(ConfigWriteOutcome.Refused(ConfigWriteRefusalReason.HostRejected), _ => { });
        service.SetCatalogueWriter(writer.Object);

        Assert.False(service.ShowPageSetupDialog());

        Assert.Equal(42.0, service.GetSizeWidthCm(), 3);
        Assert.Single(presented);
        Assert.Contains("could not be saved", presented[0], StringComparison.Ordinal);
    }

    /// <summary>A dialog seam that answers with a fixed result and records the section.</summary>
    private sealed class StubPageSetupDialogStateService(DialogResult result) : RibbonStateService
    {
        public PageSetupSection? OpenedSection { get; private set; }

        public PageSetupRequest? PrefilledRequest { get; private set; }

        public PageSetupRequest? RequestToReturn { get; set; }

        protected override DialogResult ShowPageSetupDialog(PageSetupForm dialog)
        {
            OpenedSection = dialog.Section;
            PrefilledRequest = dialog.InitialRequest;
            if (RequestToReturn is { } request)
            {
                dialog.SetValidatedRequestForTesting(request);
            }

            return result;
        }
    }

    /// <summary>Returns one fixed grid, so the workable-minimum clamp can be exercised.</summary>
    private sealed class FakePanelGridMeasurementPort(PanelCellGrid grid) : IPanelGridMeasurementPort
    {
        /// <summary>Gets how many times the host measurement was asked for.</summary>
        public int Calls { get; private set; }

        public PanelGridOutcome Measure(
            IReadOnlyList<string> includedColumns,
            IReadOnlyList<double>? bodyRowHeightsPt = null,
            GanttChartRef? chart = null)
        {
            ArgumentNullException.ThrowIfNull(includedColumns);
            _ = bodyRowHeightsPt;
            _ = chart;
            Calls++;
            return PanelGridOutcome.Ok(grid);
        }
    }

    private static Mock<IConfigCatalogueWriter> WriterMock(
        ConfigWriteOutcome outcome,
        Action<IReadOnlyDictionary<string, string>> capture)
    {
        var writer = new Mock<IConfigCatalogueWriter>();
        writer
            .Setup(candidate => candidate.WriteSettings(It.IsAny<IReadOnlyDictionary<string, string>>()))
            .Callback<IReadOnlyDictionary<string, string>>(capture)
            .Returns(outcome);
        writer
            .Setup(candidate => candidate.WriteChartSettings(
                It.IsAny<GanttChartId>(),
                It.IsAny<IReadOnlyDictionary<string, string?>>()))
            .Returns(outcome);
        return writer;
    }
}
