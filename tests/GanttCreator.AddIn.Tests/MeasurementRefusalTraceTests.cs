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

    /// <summary>
    /// ADR-0078 D4 and plan §15.5 C7: a wired locator that names no chart is "the user is on a
    /// sheet that carries no chart", so the panel of the workbook's FIRST chart must not be
    /// measured for it. The refusal is recorded and the readout keeps its previous value.
    /// </summary>
    [Fact]
    public void A_measurement_with_no_active_chart_is_refused_rather_than_measuring_the_first_chart()
    {
        List<string> records = [];
        Mock<IRollingLog> log = new();
        _ = log
            .Setup(m => m.Write(It.IsAny<string>(), It.IsAny<object[]>()))
            .Callback<string, object[]>((_, args) => records.Add(args[0]?.ToString() ?? string.Empty));
        CommandBoundary boundary = new(presenter: _ => { });
        boundary.SetLog(log.Object);
        RecordingMeasurement measurement = new();

        RibbonStateService service = new();
        service.SetCommandBoundary(boundary);
        service.SetPanelGridMeasurementPort(measurement);
        service.SetChartLocator(new NoActiveChartLocator());
        service.SetPreset(SizePresets.A4Portrait);
        service.Refresh();

        Assert.Equal(0, measurement.Calls);
        Assert.Contains(
            records,
            record => record.Contains("gantt.ribbon measure refused=NoActiveChart", StringComparison.Ordinal)
                && record.Contains("chart=none", StringComparison.Ordinal));
    }

    /// <summary>A measurement port that records every call it is asked for.</summary>
    private sealed class RecordingMeasurement : IPanelGridMeasurementPort
    {
        /// <summary>How many measurements the service requested.</summary>
        internal int Calls { get; private set; }

        public PanelGridOutcome Measure(
            IReadOnlyList<string> includedColumns,
            IReadOnlyList<double>? bodyRowHeightsPt = null,
            GanttChartRef? chart = null)
        {
            _ = includedColumns;
            _ = bodyRowHeightsPt;
            _ = chart;
            Calls++;
            return PanelGridOutcome.Refused(PanelGridRefusalReason.InvalidMeasurement);
        }
    }

    /// <summary>A locator with a wired chart layer and no chart on the active sheet.</summary>
    private sealed class NoActiveChartLocator : IGanttChartLocator
    {
        public GanttChartRef? FindActiveChart() => null;

        public IReadOnlyList<GanttChartRef> FindAllCharts() => [];

        public GanttChartRef? FindChartForSheet(string sheetName) => null;

        public IReadOnlyList<GanttChartAmbiguousCopy> FindAmbiguousCopies() => [];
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
