using GanttCreator.Core;
using GanttCreator.Office;
using Moq;

namespace GanttCreator.AddIn.Tests;

/// <summary>
/// ADR-0078 D5: a settings command acting on a duplicated chart writes that chart's override rows,
/// while the default chart and the workbook-global preferences keep writing the global rows.
/// </summary>
/// <remarks>
/// The scoped write is asserted through the writer interface, so the facts hold without an Excel
/// host. Shares the <c>diagnostics-service</c> collection because the service under test is the
/// session singleton some of these facts arm through <see cref="RibbonStateService.Reset"/>.
/// </remarks>
[Collection("diagnostics-service")]
public sealed class PerChartSettingsWriteTests : IDisposable
{
    public PerChartSettingsWriteTests() => RibbonStateService.Reset();

    public void Dispose()
    {
        RibbonStateService.Reset();
        GC.SuppressFinalize(this);
    }

    private static GanttChartRef DuplicatedChart() =>
        new(GanttChartId.New(), "Gantt (2)", GanttTableSchema.TableName + "_2");

    /// <summary>
    /// The plan's core R11.3c outcome: a scale change on the second chart is ITS override, and the
    /// first chart's global <c>TimeScale</c> row is not touched.
    /// </summary>
    [Fact]
    public void A_duplicated_chart_persists_a_scale_change_as_its_own_override()
    {
        GanttChartRef chart = DuplicatedChart();
        var writer = new Mock<IConfigCatalogueWriter>(MockBehavior.Strict);
        GanttChartId? writtenChart = null;
        IReadOnlyDictionary<string, string?>? written = null;
        _ = writer
            .Setup(w => w.WriteChartSettings(
                It.IsAny<GanttChartId>(),
                It.IsAny<IReadOnlyDictionary<string, string?>>()))
            .Callback<GanttChartId, IReadOnlyDictionary<string, string?>>(
                (chartId, values) =>
                {
                    writtenChart = chartId;
                    written = values;
                })
            .Returns(ConfigWriteOutcome.Ok());
        var service = new RibbonStateService();
        service.SetCatalogueWriter(writer.Object);
        service.SetChartLocator(new FixedChartLocator(chart));

        service.SetTimeScale(GanttTimeScale.Week);

        Assert.Equal(chart.Id, writtenChart);
        Assert.NotNull(written);
        Assert.Equal(nameof(GanttTimeScale.Week), written["TimeScale"]);
        writer.Verify(
            w => w.WriteSettings(It.IsAny<IReadOnlyDictionary<string, string>>()),
            Times.Never);
    }

    /// <summary>
    /// The default chart's settings ARE the global rows, so its write shape is unchanged.
    /// </summary>
    [Fact]
    public void The_default_chart_keeps_writing_the_global_rows()
    {
        var writer = new Mock<IConfigCatalogueWriter>(MockBehavior.Strict);
        _ = writer
            .Setup(w => w.WriteSettings(It.IsAny<IReadOnlyDictionary<string, string>>()))
            .Returns(ConfigWriteOutcome.Ok());
        var service = new RibbonStateService();
        service.SetCatalogueWriter(writer.Object);
        service.SetChartLocator(new FixedChartLocator(
            new GanttChartRef(GanttChartId.Default, "Gantt Data", GanttTableSchema.TableName)));

        service.SetTimeScale(GanttTimeScale.Week);

        writer.Verify(
            w => w.WriteSettings(It.Is<IReadOnlyDictionary<string, string>>(
                settings => settings["TimeScale"] == nameof(GanttTimeScale.Week))),
            Times.Once);
        writer.Verify(
            w => w.WriteChartSettings(
                It.IsAny<GanttChartId>(),
                It.IsAny<IReadOnlyDictionary<string, string?>>()),
            Times.Never);
    }

    /// <summary>
    /// The automatic-refresh switch is a user preference, not chart presentation: it stays in the
    /// global rows even while the second chart is active.
    /// </summary>
    [Fact]
    public void A_global_preference_still_writes_the_global_rows_on_a_duplicated_chart()
    {
        var writer = new Mock<IConfigCatalogueWriter>(MockBehavior.Strict);
        IReadOnlyDictionary<string, string>? written = null;
        _ = writer
            .Setup(w => w.WriteSettings(It.IsAny<IReadOnlyDictionary<string, string>>()))
            .Callback<IReadOnlyDictionary<string, string>>(values => written = values)
            .Returns(ConfigWriteOutcome.Ok());
        var service = new RibbonStateService();
        service.SetCatalogueWriter(writer.Object);
        service.SetChartLocator(new FixedChartLocator(DuplicatedChart()));

        service.SetAutoRefresh(false);

        Assert.NotNull(written);
        Assert.Equal(GanttAutoRefresh.SettingKey, Assert.Single(written.Keys));
        writer.Verify(
            w => w.WriteChartSettings(
                It.IsAny<GanttChartId>(),
                It.IsAny<IReadOnlyDictionary<string, string?>>()),
            Times.Never);
    }

    /// <summary>
    /// Column visibility is per-table presentation, so hiding a column on the second chart is that
    /// chart's override.
    /// </summary>
    [Fact]
    public void Hidden_columns_are_saved_to_the_duplicated_chart()
    {
        GanttChartRef chart = DuplicatedChart();
        var writer = new Mock<IConfigCatalogueWriter>(MockBehavior.Strict);
        GanttChartId? writtenChart = null;
        IReadOnlyDictionary<string, string?>? written = null;
        _ = writer
            .Setup(w => w.WriteChartSettings(
                It.IsAny<GanttChartId>(),
                It.IsAny<IReadOnlyDictionary<string, string?>>()))
            .Callback<GanttChartId, IReadOnlyDictionary<string, string?>>(
                (chartId, values) =>
                {
                    writtenChart = chartId;
                    written = values;
                })
            .Returns(ConfigWriteOutcome.Ok());
        var service = new RibbonStateService();
        service.SetCatalogueWriter(writer.Object);
        service.SetChartLocator(new FixedChartLocator(chart));

        service.ToggleAllColumnVisibility();

        Assert.Equal(chart.Id, writtenChart);
        Assert.NotNull(written);
        Assert.True(written.ContainsKey(GanttColumnVisibility.SettingKey));
        writer.Verify(
            w => w.WriteSettings(It.IsAny<IReadOnlyDictionary<string, string>>()),
            Times.Never);
    }

    /// <summary>A locator that names one chart as the active one.</summary>
    /// <param name="chart">The chart it names.</param>
    private sealed class FixedChartLocator(GanttChartRef chart) : IGanttChartLocator
    {
        /// <inheritdoc />
        public GanttChartRef? FindActiveChart() => chart;

        /// <inheritdoc />
        public IReadOnlyList<GanttChartRef> FindAllCharts() => [chart];

        /// <inheritdoc />
        public IReadOnlyList<GanttChartAmbiguousCopy> FindAmbiguousCopies() => [];

        /// <inheritdoc />
        public GanttChartRef? FindChartForSheet(string sheetName) => chart;
    }
}
