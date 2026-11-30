using GanttCreator.Core;
using GanttCreator.Office;
using Moq;

namespace GanttCreator.AddIn.Tests;

/// <summary>
/// The duplicate command's policy: resolve the active chart, ask the duplicator, present a refusal,
/// and schedule exactly one refresh for the chart that was created (ADR-0078 D3, D5).
/// </summary>
public class DuplicateChartCommandTests
{
    private static readonly GanttChartRef _source =
        new(GanttChartId.New(), "Gantt", GanttTableSchema.TableName);

    [Fact]
    public void A_successful_duplicate_schedules_one_refresh_for_the_new_chart()
    {
        GanttChartRef copy = new(GanttChartId.New(), "Gantt (2)", GanttTableSchema.TableName + "_2");
        var duplicator = new RecordingDuplicator(ChartDuplicateOutcome.Ok(copy));
        List<string> messages = [];
        List<GanttChartRef?> refreshes = [];

        ChartDuplicateOutcome outcome = DuplicateChartCommand.Run(
            duplicator, new FixedLocator(_source), messages.Add, refreshes.Add);

        Assert.True(outcome.Succeeded);
        Assert.Equal(copy, outcome.Chart);
        Assert.Empty(messages);
        Assert.Single(refreshes);
        Assert.Equal(copy, refreshes[0]);
        Assert.Equal(_source, duplicator.LastSource);
    }

    /// <summary>
    /// Plan §5 rule 5: the duplicate's FIRST write to _GanttCreatorConfig is the copy's empty
    /// settings table, so the scoped override path exists before the user edits the chart.
    /// </summary>
    [Fact]
    public void A_successful_duplicate_prepares_the_copys_empty_settings_table()
    {
        GanttChartRef copy = new(GanttChartId.New(), "Gantt (2)", GanttTableSchema.TableName + "_2");
        var duplicator = new RecordingDuplicator(ChartDuplicateOutcome.Ok(copy));
        var writer = new Mock<IConfigCatalogueWriter>(MockBehavior.Strict);
        GanttChartId? preparedChart = null;
        IReadOnlyDictionary<string, string?>? overrides = null;
        _ = writer
            .Setup(w => w.WriteChartSettings(
                It.IsAny<GanttChartId>(),
                It.IsAny<IReadOnlyDictionary<string, string?>>()))
            .Callback<GanttChartId, IReadOnlyDictionary<string, string?>>(
                (chartId, values) =>
                {
                    preparedChart = chartId;
                    overrides = values;
                })
            .Returns(ConfigWriteOutcome.Ok());
        List<string> messages = [];
        List<GanttChartRef?> refreshes = [];

        ChartDuplicateOutcome outcome = DuplicateChartCommand.Run(
            duplicator, new FixedLocator(_source), messages.Add, refreshes.Add, writer.Object);

        Assert.True(outcome.Succeeded);
        Assert.Equal(copy.Id, preparedChart);
        Assert.NotNull(overrides);
        Assert.Empty(overrides);
        Assert.Empty(messages);
        Assert.Equal(copy, Assert.Single(refreshes));
    }

    /// <summary>
    /// A copy that could not be made has nothing to scope, so no settings write is attempted.
    /// </summary>
    [Fact]
    public void A_refused_duplicate_prepares_nothing()
    {
        var duplicator = new RecordingDuplicator(
            ChartDuplicateOutcome.Refused(ChartDuplicateRefusal.CopyFailed));
        var writer = new Mock<IConfigCatalogueWriter>(MockBehavior.Strict);
        List<string> messages = [];
        List<GanttChartRef?> refreshes = [];

        ChartDuplicateOutcome outcome = DuplicateChartCommand.Run(
            duplicator, new FixedLocator(_source), messages.Add, refreshes.Add, writer.Object);

        Assert.False(outcome.Succeeded);
        Assert.Empty(refreshes);
        writer.Verify(
            w => w.WriteChartSettings(
                It.IsAny<GanttChartId>(),
                It.IsAny<IReadOnlyDictionary<string, string?>>()),
            Times.Never);
    }

    /// <summary>
    /// The copy is already valid when the table preparation runs, so a refusal on that step is
    /// reported and the new chart is still rendered from the workbook defaults.
    /// </summary>
    [Fact]
    public void A_settings_table_that_could_not_be_prepared_is_reported_and_the_copy_still_renders()
    {
        GanttChartRef copy = new(GanttChartId.New(), "Gantt (2)", GanttTableSchema.TableName + "_2");
        var duplicator = new RecordingDuplicator(ChartDuplicateOutcome.Ok(copy));
        var writer = new Mock<IConfigCatalogueWriter>(MockBehavior.Strict);
        _ = writer
            .Setup(w => w.WriteChartSettings(
                It.IsAny<GanttChartId>(),
                It.IsAny<IReadOnlyDictionary<string, string?>>()))
            .Returns(ConfigWriteOutcome.Refused(ConfigWriteRefusalReason.HostRejected));
        List<string> messages = [];
        List<GanttChartRef?> refreshes = [];

        ChartDuplicateOutcome outcome = DuplicateChartCommand.Run(
            duplicator, new FixedLocator(_source), messages.Add, refreshes.Add, writer.Object);

        Assert.True(outcome.Succeeded);
        Assert.Contains(
            messages,
            message => message.Contains("settings table could not be prepared", StringComparison.Ordinal));
        Assert.Equal(copy, Assert.Single(refreshes));
    }

    /// <summary>
    /// Plan §5 rule 2 and ADR-0055: the protected source is released for the copy, and the window is
    /// closed before the command returns so a refused copy cannot leave it released.
    /// </summary>
    [Fact]
    public void A_successful_duplicate_opens_and_closes_the_release_window_for_the_source_chart()
    {
        GanttChartRef copy = new(GanttChartId.New(), "Gantt (2)", GanttTableSchema.TableName + "_2");
        List<string> order = [];
        bool disposed = false;
        var duplicator = new RecordingDuplicator(
            ChartDuplicateOutcome.Ok(copy),
            onDuplicate: () => order.Add("copy"));
        List<string> messages = [];
        List<GanttChartRef?> refreshes = [];

        ChartDuplicateOutcome outcome = DuplicateChartCommand.Run(
            duplicator,
            new FixedLocator(_source),
            messages.Add,
            refreshes.Add,
            openReleaseWindow: chart =>
            {
                order.Add("open");
                Assert.Equal(_source, chart);
                return new TrackingScope(() => disposed = true);
            });

        Assert.True(outcome.Succeeded);
        Assert.Equal(["open", "copy"], order);
        Assert.True(disposed);
    }

    /// <summary>
    /// The window is a <c>using</c> scope, so the refusal path closes it too.
    /// </summary>
    [Fact]
    public void A_refused_duplicate_still_closes_the_release_window()
    {
        List<string> order = [];
        bool disposed = false;
        var duplicator = new RecordingDuplicator(
            ChartDuplicateOutcome.Refused(ChartDuplicateRefusal.CopyFailed),
            onDuplicate: () => order.Add("copy"));
        List<string> messages = [];

        ChartDuplicateOutcome outcome = DuplicateChartCommand.Run(
            duplicator,
            new FixedLocator(_source),
            messages.Add,
            _ => { },
            openReleaseWindow: _ =>
            {
                order.Add("open");
                return new TrackingScope(() => disposed = true);
            });

        Assert.False(outcome.Succeeded);
        Assert.Equal(["open", "copy"], order);
        Assert.True(disposed);
    }

    /// <summary>
    /// Owner default 2026-11-28: the copy inherits the rows, stated in the status bar, no dialog.
    /// </summary>
    [Fact]
    public void A_successful_duplicate_reports_the_copy_in_the_status_bar()
    {
        GanttChartRef copy = new(GanttChartId.New(), "Gantt (2)", GanttTableSchema.TableName + "_2");
        var duplicator = new RecordingDuplicator(ChartDuplicateOutcome.Ok(copy));
        List<string> messages = [];
        List<string> status = [];

        ChartDuplicateOutcome outcome = DuplicateChartCommand.Run(
            duplicator,
            new FixedLocator(_source),
            messages.Add,
            _ => { },
            announce: status.Add);

        Assert.True(outcome.Succeeded);
        string sentence = Assert.Single(status);
        Assert.Contains(copy.SheetName, sentence, StringComparison.Ordinal);
        Assert.Contains("own settings", sentence, StringComparison.Ordinal);
        Assert.Empty(messages);
    }

    /// <summary>A refusal is a dialog message only; it never reads as a success sentence.</summary>
    [Fact]
    public void A_refused_duplicate_reports_no_status_sentence()
    {
        var duplicator = new RecordingDuplicator(
            ChartDuplicateOutcome.Refused(ChartDuplicateRefusal.CopyFailed));
        List<string> messages = [];
        List<string> status = [];

        ChartDuplicateOutcome outcome = DuplicateChartCommand.Run(
            duplicator,
            new FixedLocator(_source),
            messages.Add,
            _ => { },
            announce: status.Add);

        Assert.False(outcome.Succeeded);
        Assert.Empty(status);
        Assert.Single(messages);
    }

    [Fact]
    public void A_refusal_is_presented_and_nothing_is_rendered()
    {
        var duplicator = new RecordingDuplicator(
            ChartDuplicateOutcome.Refused(ChartDuplicateRefusal.TableRenameFailed));
        List<string> messages = [];
        List<GanttChartRef?> refreshes = [];

        ChartDuplicateOutcome outcome = DuplicateChartCommand.Run(
            duplicator, new FixedLocator(_source), messages.Add, refreshes.Add);

        Assert.False(outcome.Succeeded);
        Assert.Equal(ChartDuplicateRefusal.TableRenameFailed, outcome.Refusal);
        Assert.Contains(
            messages,
            message => message.Contains("could not be named", StringComparison.Ordinal));
        Assert.Empty(refreshes);
    }

    [Fact]
    public void No_active_chart_is_presented_before_the_duplicator_runs()
    {
        var duplicator = new RecordingDuplicator(
            ChartDuplicateOutcome.Ok(new GanttChartRef(GanttChartId.New(), "Gantt (2)", "tblGanttData_2")));
        List<string> messages = [];
        List<GanttChartRef?> refreshes = [];

        ChartDuplicateOutcome outcome = DuplicateChartCommand.Run(
            duplicator, new FixedLocator(null), messages.Add, refreshes.Add);

        Assert.Equal(ChartDuplicateRefusal.NoActiveChart, outcome.Refusal);
        Assert.Equal(0, duplicator.Calls);
        Assert.Contains(
            messages,
            message => message.Contains("active Gantt chart", StringComparison.Ordinal));
        Assert.Empty(refreshes);
    }

    [Fact]
    public void The_command_rejects_null_collaborators()
    {
        Assert.Throws<ArgumentNullException>(() => DuplicateChartCommand.Run(
            null!, new FixedLocator(_source), _ => { }));
        Assert.Throws<ArgumentNullException>(() => DuplicateChartCommand.Run(
            new RecordingDuplicator(ChartDuplicateOutcome.Refused(ChartDuplicateRefusal.CopyFailed)),
            null!,
            _ => { }));
        Assert.Throws<ArgumentNullException>(() => DuplicateChartCommand.Run(
            new RecordingDuplicator(ChartDuplicateOutcome.Refused(ChartDuplicateRefusal.CopyFailed)),
            new FixedLocator(_source),
            null!));
    }

    /// <summary>A duplicator that records what it was asked to copy.</summary>
    /// <param name="outcome">The outcome it reports.</param>
    /// <param name="onDuplicate">An observer the copy calls, so a test can order the steps.</param>
    private sealed class RecordingDuplicator(ChartDuplicateOutcome outcome, Action? onDuplicate = null)
        : IChartSheetDuplicator
    {
        public int Calls { get; private set; }

        public GanttChartRef? LastSource { get; private set; }

        public ChartDuplicateOutcome Duplicate(GanttChartRef source)
        {
            Calls++;
            LastSource = source;
            onDuplicate?.Invoke();
            return outcome;
        }
    }

    /// <summary>An <see cref="IDisposable"/> that records that its scope was closed.</summary>
    /// <param name="onDispose">What to record at close.</param>
    private sealed class TrackingScope(Action onDispose) : IDisposable
    {
        public void Dispose() => onDispose();
    }

    /// <summary>A locator that names one active chart.</summary>
    /// <param name="chart">The chart it names, or <see langword="null"/> for none.</param>
    private sealed class FixedLocator(GanttChartRef? chart) : IGanttChartLocator
    {
        public GanttChartRef? FindActiveChart() => chart;

        public IReadOnlyList<GanttChartRef> FindAllCharts() => chart is null ? [] : [chart];

        public IReadOnlyList<GanttChartAmbiguousCopy> FindAmbiguousCopies() => [];

        public GanttChartRef? FindChartForSheet(string sheetName) => chart;
    }
}
