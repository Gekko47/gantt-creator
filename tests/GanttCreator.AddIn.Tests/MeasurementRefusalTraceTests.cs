using GanttCreator.Core;
using GanttCreator.Core.Logging;
using GanttCreator.Core.Scene;
using GanttCreator.Office;
using Moq;

namespace GanttCreator.AddIn.Tests;

/// <summary>
/// A refused panel measurement leaves one record naming the reason and the chart (plan §12.4).
/// </summary>
/// <remarks>
/// <see cref="RibbonStateService"/> merges a refusal into the snapshot as "keep the previous value",
/// so the stale width it leaves behind reads exactly like a fresh one. The owner's "cannot measure
/// the width" on a duplicated chart left no trace at all, which made the cause undiagnosable from the
/// log.
/// </remarks>
[Collection("diagnostics-service")]
public sealed class MeasurementRefusalTraceTests : IDisposable
{
    public MeasurementRefusalTraceTests() => RibbonStateService.Reset();

    public void Dispose()
    {
        RibbonStateService.Reset();
        GC.SuppressFinalize(this);
    }

    [Fact]
    public void A_refused_measurement_records_the_reason_and_the_chart()
    {
        GanttChartRef chart = new(GanttChartId.New(), "Gantt Data (2)", "tblGanttData_2");
        List<string> records = [];
        Mock<IRollingLog> log = new();
        _ = log
            .Setup(m => m.Write(It.IsAny<string>(), It.IsAny<object[]>()))
            .Callback<string, object[]>((_, args) => records.Add(args[0]?.ToString() ?? string.Empty));
        CommandBoundary boundary = new(presenter: _ => { });
        boundary.SetLog(log.Object);

        RibbonStateService service = new();
        service.SetCommandBoundary(boundary);
        service.SetPanelGridMeasurementPort(new RefusingMeasurement());
        service.SetChartLocator(new FixedLocator(chart));
        service.SetPreset(SizePresets.A4Portrait);
        service.Refresh();

        List<string> refusals =
        [
            .. records.Where(candidate =>
                candidate.Contains("gantt.ribbon measure refused=", StringComparison.Ordinal)),
        ];

        Assert.NotEmpty(refusals);
        Assert.All(
            refusals,
            record =>
            {
                Assert.Contains("refused=InvalidMeasurement", record, StringComparison.Ordinal);
                Assert.Contains($"chart={chart.Id.Value}", record, StringComparison.Ordinal);
                Assert.Contains("columns=", record, StringComparison.Ordinal);
            });
    }

    /// <summary>A measurement port that always refuses.</summary>
    private sealed class RefusingMeasurement : IPanelGridMeasurementPort
    {
        public PanelGridOutcome Measure(
            IReadOnlyList<string> includedColumns,
            IReadOnlyList<double>? bodyRowHeightsPt = null,
            GanttChartRef? chart = null) =>
            PanelGridOutcome.Refused(PanelGridRefusalReason.InvalidMeasurement);
    }

    /// <summary>A locator that names one chart, as the live locator would on its sheet.</summary>
    private sealed class FixedLocator(GanttChartRef chart) : IGanttChartLocator
    {
        public GanttChartRef? FindActiveChart() => chart;

        public IReadOnlyList<GanttChartRef> FindAllCharts() => [chart];

        public GanttChartRef? FindChartForSheet(string sheetName) => chart;

        public IReadOnlyList<GanttChartAmbiguousCopy> FindAmbiguousCopies() => [];
    }
}
