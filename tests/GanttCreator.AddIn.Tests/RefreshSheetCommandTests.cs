using System.Diagnostics;
using ExcelDna.Integration.CustomUI;
using GanttCreator.Core;
using GanttCreator.Office;
using Moq;

namespace GanttCreator.AddIn.Tests;

/// <summary>
/// R4.8A D1: the refresh command is a boundary, not an orchestrator. It invokes the
/// service exactly once and presents what comes back.
/// </summary>
/// <remarks>
/// The claim worth testing is the negative one — that the command holds no pipeline
/// of its own. A test cannot assert the absence of code directly, so it asserts the
/// observable consequences: exactly one invocation, no retry, and no presentation on
/// success.
/// </remarks>
// Shares the diagnostics-service collection: this class drives product callbacks that
// resolve the process-wide CommandBoundary/DiagnosticsService singletons at call time, so
// running it beside the host-lifecycle tests injects technical records into their logs.
[Collection("diagnostics-service")]
public class RefreshSheetCommandTests
{
    /// <summary>
    /// The default chart's context, for the passes that name no particular chart. The default chart
    /// is a real chart (ADR-0078 D1), so this replaces what the old parameterless call meant.
    /// </summary>
    private static ChartContext DefaultContext { get; } = ChartContext.Create(
        new GanttChartRef(
            GanttChartId.Default,
            GanttWorkbookContract.GanttSheetLabel,
            GanttTableSchema.TableName));

    private static GanttRefreshOutcome Success() =>
        GanttRefreshOutcome.Ok([], shapesWritten: 3, durationCellsWritten: 2, styleKeyCellsWritten: 0);

    private static GanttRefreshOutcome Refused(GanttRefreshRefusal refusal) =>
        GanttRefreshOutcome.Refused(refusal, "the chart could not be refreshed");

    /// <summary>
    /// The command invokes the orchestrator exactly once.
    /// </summary>
    /// <remarks>
    /// Once, not "at least once". A retry loop would re-run the whole pipeline against
    /// a chart the first attempt already partly wrote, which is how a transient COM
    /// refusal becomes a corrupted sheet.
    /// </remarks>
    [Fact]
    public void Run_invokes_the_orchestrator_exactly_once()
    {
        var orchestrator = new Mock<IGanttRefreshOrchestrator>();
        _ = orchestrator.Setup(o => o.Refresh(It.IsAny<ChartContext>())).Returns(Success());

        RefreshSheetCommand.Run(orchestrator.Object, _ => { }, DefaultContext);

        orchestrator.Verify(o => o.Refresh(It.IsAny<ChartContext>()), Times.Once);
    }

    /// <summary>
    /// R11.3e: a supplied chart is forwarded to the orchestrator rather than silently dropped,
    /// so the pass renders the sheet the user is looking at instead of the first readable chart.
    /// </summary>
    [Fact]
    public void Run_forwards_the_chart_it_was_given()
    {
        var orchestrator = new Mock<IGanttRefreshOrchestrator>();
        _ = orchestrator.Setup(o => o.Refresh(It.IsAny<ChartContext>())).Returns(Success());
        GanttChartRef chart = new(GanttChartId.New(), "Gantt 2", "tblGanttData_2");

        RefreshSheetCommand.Run(orchestrator.Object, _ => { }, ChartContext.Create(chart));

        // Exactly once, and only for that chart: the seam has no null arm left to reach the
        // historical first-match pass through (plan §16.9 C5c).
        orchestrator.Verify(o => o.Refresh(It.Is<ChartContext>(candidate => candidate.Chart == chart)), Times.Once);
        orchestrator.Verify(o => o.Refresh(It.IsAny<ChartContext>()), Times.Once);
    }

    /// <summary>
    /// R11.3e: with no Excel host there is no active chart, so the explicit pass keeps the
    /// historical first-match behaviour instead of failing to resolve.
    /// </summary>
    [Fact]
    public void ResolveActiveChart_returns_null_without_a_host()
    {
        Assert.Null(RefreshSheetCommand.ResolveActiveChart(null));
        Assert.Null(RefreshSheetCommand.ResolveActiveChart(new object()));
    }

    /// <summary>
    /// The live factory enables batch template reuse, so a create-heavy refresh does not pay
    /// the per-shape style block the staging copy path already removed.
    /// </summary>
    /// <remarks>
    /// The flag is opt-in and has no behavioural effect outside a reconcile batch; this pin
    /// exists because a live caller that forgets it silently keeps the old create cost while
    /// every test stays green.
    /// </remarks>
    [Fact]
    public void The_live_shape_writer_reuses_create_templates()
    {
        ExcelShapeWriter writer = RefreshSheetCommand.CreateLiveShapeWriter(null, _ => { });

        Assert.True(writer.ReusesTemplates);
    }

    /// <summary>A successful refresh presents nothing.</summary>
    [Fact]
    public void Run_presents_nothing_when_the_refresh_succeeded()
    {
        var orchestrator = new Mock<IGanttRefreshOrchestrator>();
        _ = orchestrator.Setup(o => o.Refresh(It.IsAny<ChartContext>())).Returns(Success());
        var presented = new List<string>();

        RefreshSheetCommand.Run(orchestrator.Object, presented.Add, DefaultContext);

        Assert.Empty(presented);
    }

    /// <summary>A refusal is presented with the orchestrator's own message.</summary>
    [Fact]
    public void Run_presents_the_orchestrators_message_on_a_refusal()
    {
        var orchestrator = new Mock<IGanttRefreshOrchestrator>();
        _ = orchestrator
            .Setup(o => o.Refresh(It.IsAny<ChartContext>()))
            .Returns(Refused(GanttRefreshRefusal.BlockingValidationErrors));
        var presented = new List<string>();

        RefreshSheetCommand.Run(orchestrator.Object, presented.Add, DefaultContext);

        Assert.Equal("the chart could not be refreshed", Assert.Single(presented));
    }

    /// <summary>
    /// A presenter that throws degrades to no dialog rather than escaping into Excel.
    /// </summary>
    /// <remarks>
    /// The refresh has already happened by the time the presenter runs, so escaping
    /// would surface an error to the user for work that was done. This is the same
    /// containment the AddRow command applies.
    /// </remarks>
    [Fact]
    public void A_presenter_that_throws_does_not_escape_into_excel()
    {
        var orchestrator = new Mock<IGanttRefreshOrchestrator>();
        _ = orchestrator
            .Setup(o => o.Refresh(It.IsAny<ChartContext>()))
            .Returns(Refused(GanttRefreshRefusal.TargetProtected));

        RefreshSheetCommand.Run(
            orchestrator.Object,
            _ => throw new InvalidOperationException("no UI"),
            DefaultContext);
    }

    /// <summary>
    /// A partial refresh is presented, not swallowed.
    /// </summary>
    /// <remarks>
    /// This is the case where the sheet is in a state the user must know about, so
    /// suppressing the dialog because "the command usually stays quiet on success"
    /// would be exactly wrong. The command does not inspect the reason — it presents
    /// whatever the orchestrator reports — and this test pins that it does not
    /// special-case the partial one away.
    /// </remarks>
    [Fact]
    public void A_partial_refresh_is_presented_to_the_user()
    {
        var orchestrator = new Mock<IGanttRefreshOrchestrator>();
        _ = orchestrator
            .Setup(o => o.Refresh(It.IsAny<ChartContext>()))
            .Returns(Refused(GanttRefreshRefusal.PartialReconciliation));
        var presented = new List<string>();

        RefreshSheetCommand.Run(orchestrator.Object, presented.Add, DefaultContext);

        Assert.Single(presented);
    }

    /// <summary>Null arguments are refused at the boundary.</summary>
    [Fact]
    public void Run_refuses_null_arguments()
    {
        var orchestrator = new Mock<IGanttRefreshOrchestrator>();
        _ = orchestrator.Setup(o => o.Refresh(It.IsAny<ChartContext>())).Returns(Success());

        Assert.Throws<ArgumentNullException>(() => RefreshSheetCommand.Run(null!, _ => { }, DefaultContext));
        Assert.Throws<ArgumentNullException>(() => RefreshSheetCommand.Run(orchestrator.Object, null!, DefaultContext));

        // The context is the chart the pass acts on, so a null context is a caller that has not
        // decided — the same refusal the ChartContext factory makes (plan §16.9 C5c).
        Assert.Throws<ArgumentNullException>(
            () => RefreshSheetCommand.Run(orchestrator.Object, _ => { }, context: null!));
    }

    /// <summary>
    /// The command names no Excel interop type, so the AddIn's existing
    /// CS0433 duplicate-type hazard is not reintroduced.
    /// </summary>
    [Fact]
    public void The_command_source_names_no_interop_type()
    {
        string path = Path.Combine(
            FindRepositoryRoot(),
            "src/GanttCreator.AddIn/RefreshSheetCommand.cs");

        string source = File.ReadAllText(path);

        Assert.DoesNotContain("Microsoft.Office.Interop", source, StringComparison.OrdinalIgnoreCase);
        Assert.DoesNotContain("Interop.Excel", source, StringComparison.OrdinalIgnoreCase);
    }

    // ---------------------------------------------------------------------
    // R8.8 — a completed refresh marks the chart current for Export PNG.
    // ---------------------------------------------------------------------

    /// <summary>
    /// A completed pass marks the chart current for Export PNG, clears the status bar and
    /// republishes the snapshot with one full invalidation (R8.8, owner ruling 2026-11-27).
    /// </summary>
    /// <remarks>
    /// This replaces a source-text fact that grepped the postlude for
    /// <c>MarkChartRenderCurrent</c>. That pin proved the strings existed, not that the pass ran:
    /// the postlude body had no coverage at all. These facts execute it. The seven-control
    /// invalidation list is gone, so the observable is one full <c>Invalidate</c>; a partial
    /// list could never re-ask the data-gated controls (Critical Interval, Expand all).
    /// </remarks>
    [Fact]
    public void A_completed_pass_marks_the_chart_current_and_clears_the_status_bar()
    {
        var adapter = new TestExcelApplicationAdapter();
        var ribbon = new Mock<IRibbonUI>();
        RibbonStateService service = FreshService(adapter, ribbon);
        long started = Stopwatch.GetTimestamp();

        try
        {
            RefreshSheetCommand.FinishRefresh(
                service,
                Success(),
                started,
                Stopwatch.GetTimestamp(),
                _ => { },
                automatic: true);

            Assert.True(service.ChartRenderCurrent);
            Assert.Equal(1, adapter.ClearStatusBarCount);
            Assert.Equal(0, InvalidationCount(ribbon));
            Assert.Equal(1, FullInvalidationCount(ribbon));
        }
        finally
        {
            RibbonStateService.Reset();
        }
    }

    /// <summary>
    /// A refused pass presents the orchestrator's own sentence exactly once, leaves the chart
    /// not current, and still republishes the snapshot (owner ruling 2026-11-27).
    /// </summary>
    /// <remarks>
    /// The refusal is the case the republish exists for: a Type edit that blocks the render
    /// still changed the sheet, so the cell-aware controls must describe the new Type even
    /// though the chart keeps its last state.
    /// </remarks>
    [Fact]
    public void A_refused_pass_presents_once_and_leaves_the_chart_not_current()
    {
        var adapter = new TestExcelApplicationAdapter();
        var ribbon = new Mock<IRibbonUI>();
        RibbonStateService service = FreshService(adapter, ribbon);
        var presented = new List<string>();
        long started = Stopwatch.GetTimestamp();

        try
        {
            RefreshSheetCommand.FinishRefresh(
                service,
                Refused(GanttRefreshRefusal.BlockingValidationErrors),
                started,
                Stopwatch.GetTimestamp(),
                presented.Add,
                automatic: true);

            Assert.False(service.ChartRenderCurrent);
            Assert.Equal("the chart could not be refreshed", Assert.Single(presented));
            Assert.Equal(0, adapter.ClearStatusBarCount);
            Assert.Equal(0, InvalidationCount(ribbon));
            Assert.Equal(1, FullInvalidationCount(ribbon));
        }
        finally
        {
            RibbonStateService.Reset();
        }
    }

    /// <summary>CR01 proof point (3): a successful pass whose captured generation is stale
    /// publishes no accepted facts for its chart; validation still lands on that chart.</summary>
    [Fact]
    public void A_stale_generation_pass_publishes_no_accepted_facts()
    {
        var adapter = new TestExcelApplicationAdapter();
        var ribbon = new Mock<IRibbonUI>();
        RibbonStateService service = FreshService(adapter, ribbon);
        GanttChartRef chart = new(GanttChartId.New(), "SheetA", "tblGanttData");
        GanttValidationIssue issue = new(
            3, "Start", "InvalidDate", GanttValidationSeverity.Error, "Enter a valid start date.");
        GanttRefreshOutcome outcome = GanttRefreshOutcome.Ok(
            [issue], shapesWritten: 3, durationCellsWritten: 0, styleKeyCellsWritten: 0) with
        {
            ScenePrimitiveIds = ["1:Bar"],
        };
        long started = Stopwatch.GetTimestamp();

        try
        {
            RefreshSheetCommand.FinishRefresh(
                service,
                outcome,
                started,
                Stopwatch.GetTimestamp(),
                _ => { },
                automatic: true,
                chart: chart,
                generation: service.WorkbookGeneration - 1);

            Assert.False(service.TryGetCurrentScenePrimitiveIds(chart, out _));
            Assert.False(service.ChartRenderCurrent);
            Assert.Equal(0, adapter.ClearStatusBarCount);
        }
        finally
        {
            RibbonStateService.Reset();
        }
    }

    /// <summary>CR01: with the generation current, accepted facts publish against the pass
    /// chart and are invisible to any other chart.</summary>
    [Fact]
    public void A_current_generation_pass_publishes_against_its_chart_only()
    {
        var adapter = new TestExcelApplicationAdapter();
        var ribbon = new Mock<IRibbonUI>();
        RibbonStateService service = FreshService(adapter, ribbon);
        GanttChartRef chart = new(GanttChartId.New(), "SheetA", "tblGanttData");
        GanttChartRef other = new(GanttChartId.New(), "SheetB", "tblGanttData_2");
        GanttRefreshOutcome outcome = Success() with { ScenePrimitiveIds = ["1:Bar"] };
        long started = Stopwatch.GetTimestamp();

        try
        {
            RefreshSheetCommand.FinishRefresh(
                service,
                outcome,
                started,
                Stopwatch.GetTimestamp(),
                _ => { },
                automatic: true,
                chart: chart,
                generation: service.WorkbookGeneration);

            Assert.True(service.TryGetCurrentScenePrimitiveIds(chart, out IReadOnlySet<string> ids));
            Assert.Contains("1:Bar", ids);
            Assert.False(service.TryGetCurrentScenePrimitiveIds(other, out _));
        }
        finally
        {
            RibbonStateService.Reset();
        }
    }

    /// <summary>D1 (CR01, ARCHITECTURE §1.3): same-workbook navigation to another chart before
    /// the queued pass publishes still publishes the origin chart's accepted facts — existence
    /// by identity in the active workbook is the proof, not active-chart equality.</summary>
    [Fact]
    public void A_pass_for_a_chart_no_longer_active_but_still_in_the_workbook_publishes_its_facts()
    {
        var adapter = new TestExcelApplicationAdapter();
        var ribbon = new Mock<IRibbonUI>();
        RibbonStateService service = FreshService(adapter, ribbon);
        GanttChartRef chart = new(GanttChartId.New(), "SheetA", "tblGanttData");
        GanttChartRef other = new(GanttChartId.New(), "SheetB", "tblGanttData_2");
        var locator = new Mock<IGanttChartLocator>();
        _ = locator.Setup(candidate => candidate.FindActiveChart()).Returns(other);
        _ = locator.Setup(candidate => candidate.FindAllCharts()).Returns([chart, other]);
        service.SetChartLocator(locator.Object);
        GanttRefreshOutcome outcome = Success() with { ScenePrimitiveIds = ["1:Bar"] };
        long started = Stopwatch.GetTimestamp();

        try
        {
            RefreshSheetCommand.FinishRefresh(
                service,
                outcome,
                started,
                Stopwatch.GetTimestamp(),
                _ => { },
                automatic: true,
                chart: chart,
                generation: service.WorkbookGeneration);

            Assert.True(service.TryGetCurrentScenePrimitiveIds(chart, out IReadOnlySet<string> ids));
            Assert.Contains("1:Bar", ids);
            Assert.False(service.TryGetCurrentScenePrimitiveIds(other, out _));
        }
        finally
        {
            RibbonStateService.Reset();
        }
    }

    /// <summary>D1 (CR01): a chart absent from the active workbook (foreign workbook) publishes
    /// nothing even with the generation current — existence by identity is required.</summary>
    [Fact]
    public void A_pass_for_a_chart_absent_from_the_active_workbook_publishes_no_accepted_facts()
    {
        var adapter = new TestExcelApplicationAdapter();
        var ribbon = new Mock<IRibbonUI>();
        RibbonStateService service = FreshService(adapter, ribbon);
        GanttChartRef chart = new(GanttChartId.New(), "SheetA", "tblGanttData");
        GanttChartRef other = new(GanttChartId.New(), "SheetB", "tblGanttData_2");
        var locator = new Mock<IGanttChartLocator>();
        _ = locator.Setup(candidate => candidate.FindActiveChart()).Returns(other);
        _ = locator.Setup(candidate => candidate.FindAllCharts()).Returns([other]);
        service.SetChartLocator(locator.Object);
        GanttRefreshOutcome outcome = Success() with { ScenePrimitiveIds = ["1:Bar"] };
        long started = Stopwatch.GetTimestamp();

        try
        {
            RefreshSheetCommand.FinishRefresh(
                service,
                outcome,
                started,
                Stopwatch.GetTimestamp(),
                _ => { },
                automatic: true,
                chart: chart,
                generation: service.WorkbookGeneration);

            Assert.False(service.TryGetCurrentScenePrimitiveIds(chart, out _));
            Assert.False(service.TryGetCurrentScenePrimitiveIds(other, out _));
            Assert.Equal(0, adapter.ClearStatusBarCount);
        }
        finally
        {
            RibbonStateService.Reset();
        }
    }

    /// <summary>Creates a fresh session service over the supplied substitutes.</summary>
    /// <param name="adapter">The Excel application substitute.</param>
    /// <param name="ribbon">The ribbon substitute.</param>
    /// <returns>The service the postlude writes to.</returns>
    private static RibbonStateService FreshService(
        TestExcelApplicationAdapter adapter,
        Mock<IRibbonUI> ribbon)
    {
        RibbonStateService.Reset();
        RibbonStateService service = RibbonStateService.Instance;
        service.SetApplicationAdapter(adapter);
        service.SetRibbon(ribbon.Object);
        return service;
    }

    /// <summary>Counts the targeted invalidations the postlude requested.</summary>
    /// <param name="ribbon">The ribbon substitute.</param>
    /// <returns>The number of <see cref="IRibbonUI.InvalidateControl"/> calls.</returns>
    private static int InvalidationCount(Mock<IRibbonUI> ribbon) =>
        ribbon.Invocations.Count(invocation =>
            invocation.Method.Name == nameof(IRibbonUI.InvalidateControl));

    /// <summary>Counts the full ribbon invalidations the republish requested.</summary>
    /// <param name="ribbon">The ribbon substitute.</param>
    /// <returns>The number of <see cref="IRibbonUI.Invalidate"/> calls.</returns>
    private static int FullInvalidationCount(Mock<IRibbonUI> ribbon) =>
        ribbon.Invocations.Count(invocation =>
            invocation.Method.Name == nameof(IRibbonUI.Invalidate));

    private static string FindRepositoryRoot()
    {
        var directory = new DirectoryInfo(AppContext.BaseDirectory);
        while (directory is not null)
        {
            if (Directory.Exists(Path.Combine(directory.FullName, "src"))
                && File.Exists(Path.Combine(directory.FullName, "GanttCreator.slnx")))
            {
                return directory.FullName;
            }

            directory = directory.Parent;
        }

        throw new DirectoryNotFoundException(
            "Could not locate the repository root (a directory holding src/ and GanttCreator.slnx).");
    }
}
