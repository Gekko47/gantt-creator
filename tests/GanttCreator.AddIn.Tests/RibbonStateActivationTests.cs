
using ExcelDna.Integration.CustomUI;
using GanttCreator.Core;
using GanttCreator.Core.Logging;
using GanttCreator.Office;
using Moq;
using Excel = Microsoft.Office.Interop.Excel;
using static GanttCreator.AddIn.Tests.RibbonStateTestSupport;

namespace GanttCreator.AddIn.Tests;

/// <summary>
/// Activation, capture and invalidation for <see cref="RibbonStateService"/>: one subscription per
/// activation, one capture and one invalidation per workbook-state event, the previous snapshot kept
/// when a capture fails, and the invalidate call that never throws into Excel.
/// </summary>
/// <remarks>
/// Shares the <c>diagnostics-service</c> collection: these facts arm the same session singleton the
/// host-lifecycle facts arm and reset, so xUnit runs the collection's classes sequentially. The
/// constructor and <see cref="Dispose"/> reset it around every fact.
/// </remarks>
[Collection("diagnostics-service")]
public sealed class RibbonStateActivationTests : IDisposable
{
    public RibbonStateActivationTests() => RibbonStateService.Reset();

    public void Dispose()
    {
        RibbonStateService.Reset();
        GC.SuppressFinalize(this);
    }
    [Fact]
    public void Activate_subscribes_workbook_state_changes_once()
    {
        var adapter = new TestExcelApplicationAdapter { ActiveWorkbook = true };
        _ = Arm(adapter);

        Assert.Equal(1, adapter.WorkbookStateSubscribeCount);
        Assert.Equal(0, adapter.WorkbookStateDisposeCount);
    }

    [Fact]
    public void Activate_twice_replaces_the_subscription_instead_of_double_subscribing()
    {
        var adapter = new TestExcelApplicationAdapter { ActiveWorkbook = true };
        var service = Arm(adapter);

        service.Activate();

        Assert.Equal(2, adapter.WorkbookStateSubscribeCount);
        Assert.Equal(1, adapter.WorkbookStateDisposeCount);
    }

    /// <summary>
    /// R9.4: the duplicate proof's scene authority is valid only while the render is current.
    /// The refresh postlude publishes the identifiers after marking the render current, and the
    /// workbook-change path clears both together, so the invariant holds in both directions.
    /// </summary>
    [Fact]
    public void Chart_render_current_implies_the_scene_identifiers_are_published()
    {
        var adapter = new TestExcelApplicationAdapter { ActiveWorkbook = true };
        var service = Arm(adapter);

        Assert.False(service.TryGetCurrentScenePrimitiveIds(out _));

        service.SetCurrentScenePrimitiveIds(["1:Bar"]);
        service.MarkChartRenderCurrent();

        Assert.True(service.ChartRenderCurrent);
        Assert.True(service.TryGetCurrentScenePrimitiveIds(out IReadOnlySet<string> ids));
        Assert.Equal(["1:Bar"], ids);

        adapter.RaiseWorkbookStateChanged();

        Assert.False(service.ChartRenderCurrent);
        Assert.False(service.TryGetCurrentScenePrimitiveIds(out _));
    }

    [Fact]
    public void Activate_keeps_an_injected_adapter_even_when_the_host_application_is_live()
    {
        // Regression (2026-11-02). Activate used to re-probe
        // ExcelDnaUtil.Application unconditionally and replace whatever adapter
        // had been injected. That probe resolves the RUNNING Excel instance, so
        // simply having Excel open on the machine replaced the fake with a real
        // adapter over the developer's workbook: WorkbookStateSubscribeCount read 0, the
        // captured facts came from that workbook, and 12 tests went red without
        // any source change. An injected adapter is authoritative.
        var service = new HostApplicationRibbonStateService(new object());
        var adapter = new TestExcelApplicationAdapter { ActiveWorkbook = true };
        service.SetApplicationAdapter(adapter);

        service.Activate();

        Assert.Same(adapter, service.GetApplicationAdapter());
        Assert.Equal(1, adapter.WorkbookStateSubscribeCount);
    }

    [Fact]
    public void Activate_adopts_the_host_application_when_no_adapter_was_injected()
    {
        // The other half of the same contract. AddInHost injects no adapter when
        // Excel-DNA has not exposed an application yet (AutoOpen can run first),
        // so Activate must supply one once the application becomes available;
        // the ribbon onLoad and the queued fallback both rely on that.
        var service = new HostApplicationRibbonStateService(new object());
        Assert.Null(service.GetApplicationAdapter());

        service.Activate();

        Assert.IsType<ExcelApplicationAdapter>(service.GetApplicationAdapter());
    }

    [Fact]
    public void A_workbook_state_change_captures_once_and_invalidates_once()
    {
        var adapter = new TestExcelApplicationAdapter { ActiveWorkbook = false };
        var ribbon = new Mock<IRibbonUI>();
        _ = Arm(adapter, ribbon: ribbon.Object);
        var capturesBefore = adapter.ActiveWorkbookReads;
        var invalidationsBefore = CountInvalidations(ribbon);

        adapter.RaiseWorkbookStateChanged();

        Assert.Equal(capturesBefore + 1, adapter.ActiveWorkbookReads);
        Assert.Equal(invalidationsBefore + 1, CountInvalidations(ribbon));
    }

    [Fact]
    public void Refresh_captures_once_and_invalidates_once()
    {
        var adapter = new TestExcelApplicationAdapter { ActiveWorkbook = true };
        var ribbon = new Mock<IRibbonUI>();
        var service = Arm(adapter, ribbon: ribbon.Object);
        var capturesBefore = adapter.ActiveWorkbookReads;
        var invalidationsBefore = CountInvalidations(ribbon);

        service.Refresh();

        Assert.Equal(capturesBefore + 1, adapter.ActiveWorkbookReads);
        Assert.Equal(invalidationsBefore + 1, CountInvalidations(ribbon));
    }

    [Fact]
    public void A_failed_capture_keeps_the_previous_snapshot()
    {
        // Snapshot stickiness (work item R1.5): a throwing capture must not
        // drive the Ribbon from a transient failure.
        var adapter = new TestExcelApplicationAdapter { ActiveWorkbook = true };
        var service = Arm(adapter, () => true);
        adapter.ThrowOnHasActiveWorkbook = true;

        var exception = Record.Exception(() => service.Refresh());

        Assert.Null(exception);
        Assert.True(service.GetEnabled(RibbonControlIds.Diagnostics));
        Assert.True(service.GetEnabled(RibbonControlIds.OpenLog));
    }

    [Fact]
    public void A_not_determinable_source_keeps_the_previous_value()
    {
        var adapter = new TestExcelApplicationAdapter { ActiveWorkbook = true };
        bool? logAvailable = true;
        var service = Arm(adapter, () => logAvailable);

        adapter.ActiveWorkbook = null;
        logAvailable = null;
        service.Refresh();

        Assert.True(service.GetEnabled(RibbonControlIds.Diagnostics));
        Assert.True(service.GetEnabled(RibbonControlIds.OpenLog));
    }

    [Fact]
    public void Reset_restores_the_initial_snapshot_and_detaches_the_subscription_exactly_once()
    {
        var adapter = new TestExcelApplicationAdapter { ActiveWorkbook = true };
        _ = Arm(adapter, () => true);

        RibbonStateService.Reset();

        Assert.Equal(1, adapter.WorkbookStateDisposeCount);
        var fresh = RibbonStateService.Instance;
        Assert.False(fresh.GetEnabled(RibbonControlIds.Diagnostics));
        Assert.False(fresh.GetEnabled(RibbonControlIds.OpenLog));
    }

    [Fact]
    public void InvalidateControl_invalidates_the_control_once_for_a_valid_id()
    {
        var adapter = new TestExcelApplicationAdapter { ActiveWorkbook = true };
        var ribbon = new Mock<IRibbonUI>();
        var service = Arm(adapter, ribbon: ribbon.Object);

        service.InvalidateControl(RibbonControlIds.Diagnostics);

        Assert.Equal(
            1,
            ribbon.Invocations.Count(invocation => invocation.Method.Name == nameof(IRibbonUI.InvalidateControl)));
    }

    [Fact]
    public void InvalidateControl_is_a_no_op_for_null_or_whitespace_ids()
    {
        var adapter = new TestExcelApplicationAdapter { ActiveWorkbook = true };
        var ribbon = new Mock<IRibbonUI>();
        var service = Arm(adapter, ribbon: ribbon.Object);

        service.InvalidateControl(null);
        service.InvalidateControl(string.Empty);
        service.InvalidateControl("   ");

        Assert.Equal(
            0,
            ribbon.Invocations.Count(invocation => invocation.Method.Name == nameof(IRibbonUI.InvalidateControl)));
    }

    [Fact]
    public void InvalidateControl_never_throws_when_the_ribbon_call_fails()
    {
        var adapter = new TestExcelApplicationAdapter { ActiveWorkbook = true };
        var ribbon = new Mock<IRibbonUI>();
        ribbon
            .Setup(r => r.InvalidateControl(It.IsAny<string>()))
            .Throws(new InvalidOperationException("ribbon gone"));
        var service = Arm(adapter, ribbon: ribbon.Object);

        var exception = Record.Exception(() => service.InvalidateControl(RibbonControlIds.Diagnostics));

        Assert.Null(exception);
    }

    // ---------------------------------------------------------------------
    // R5.26 — the activation-only reconcile (D2, D3, D4).
    // ---------------------------------------------------------------------

    [Fact]
    public void A_workbook_activation_reconciles_the_active_chart()
    {
        var adapter = new TestExcelApplicationAdapter { ActiveWorkbook = true };
        var service = Arm(adapter);
        var reconciler = new TestProtectionReconciler();
        var chart = Chart();
        service.SetProtectionReconciler(reconciler);
        service.SetChartLocator(new TestChartLocator(chart));
        service.SetCatalogueReader(ReaderWith(("ProtectGanttSheet", "TRUE")).Object);

        adapter.RaiseWorkbookActivated();

        var call = Assert.Single(reconciler.Calls);
        Assert.Same(chart, call.Chart);
        Assert.True(call.Protects);
    }

    [Fact]
    public void A_workbook_state_change_does_not_reconcile()
    {
        var adapter = new TestExcelApplicationAdapter { ActiveWorkbook = true };
        var service = Arm(adapter);
        var reconciler = new TestProtectionReconciler();
        service.SetProtectionReconciler(reconciler);
        service.SetChartLocator(new TestChartLocator(Chart()));
        service.SetCatalogueReader(ReaderWith(("ProtectGanttSheet", "TRUE")).Object);

        adapter.RaiseWorkbookStateChanged();

        Assert.Empty(reconciler.Calls);
    }

    [Fact]
    public void A_deactivate_event_does_not_reconcile()
    {
        var adapter = new TestExcelApplicationAdapter { ActiveWorkbook = true };
        var service = Arm(adapter);
        var reconciler = new TestProtectionReconciler();
        service.SetProtectionReconciler(reconciler);
        service.SetChartLocator(new TestChartLocator(Chart()));
        service.SetCatalogueReader(ReaderWith(("ProtectGanttSheet", "TRUE")).Object);

        adapter.RaiseWorkbookDeactivated();

        Assert.Empty(reconciler.Calls);
    }

    [Fact]
    public void A_new_workbook_event_does_not_reconcile()
    {
        var adapter = new TestExcelApplicationAdapter { ActiveWorkbook = true };
        var service = Arm(adapter);
        var reconciler = new TestProtectionReconciler();
        service.SetProtectionReconciler(reconciler);
        service.SetChartLocator(new TestChartLocator(Chart()));
        service.SetCatalogueReader(ReaderWith(("ProtectGanttSheet", "TRUE")).Object);

        adapter.RaiseNewWorkbook();

        Assert.Empty(reconciler.Calls);
    }

    [Fact]
    public void Activate_reconciles_the_active_chart()
    {
        var adapter = new TestExcelApplicationAdapter { ActiveWorkbook = true };
        var service = new RibbonStateService();
        var reconciler = new TestProtectionReconciler();
        var chart = Chart();
        service.SetApplicationAdapter(adapter);
        service.SetProtectionReconciler(reconciler);
        service.SetChartLocator(new TestChartLocator(chart));
        service.SetCatalogueReader(ReaderWith(("ProtectGanttSheet", "TRUE")).Object);

        service.Activate();

        var call = Assert.Single(reconciler.Calls);
        Assert.Same(chart, call.Chart);
        Assert.True(call.Protects);
    }

    [Fact]
    public void Activation_on_a_non_chart_sheet_does_not_reconcile()
    {
        var adapter = new TestExcelApplicationAdapter { ActiveWorkbook = true };
        var service = Arm(adapter);
        var reconciler = new TestProtectionReconciler();
        service.SetProtectionReconciler(reconciler);
        service.SetChartLocator(new TestChartLocator(null));
        service.SetCatalogueReader(ReaderWith(("ProtectGanttSheet", "TRUE")).Object);

        adapter.RaiseWorkbookActivated();

        Assert.Empty(reconciler.Calls);
    }

    [Fact]
    public void A_workbook_state_change_reads_the_configuration_once()
    {
        var adapter = new TestExcelApplicationAdapter { ActiveWorkbook = true };
        var service = Arm(adapter);
        var reader = ReaderWith(("ProtectGanttSheet", "TRUE"));
        service.SetCatalogueReader(reader.Object);
        int before = reader.Invocations.Count(
            invocation => invocation.Method.Name == nameof(IConfigCatalogueReader.Read));

        adapter.RaiseWorkbookStateChanged();

        int after = reader.Invocations.Count(
            invocation => invocation.Method.Name == nameof(IConfigCatalogueReader.Read));
        Assert.Equal(before + 1, after);
    }

    /// <summary>
    /// One activation reads the configuration once (R5.26 D4, review F1/F5). The fake models one
    /// real <c>WorkbookActivate</c> as one delivery, so a second subscriptions's handler would show
    /// up as a second read here.
    /// </summary>
    [Fact]
    public void A_workbook_activation_reads_the_configuration_once()
    {
        var adapter = new TestExcelApplicationAdapter { ActiveWorkbook = true };
        var service = Arm(adapter);
        var reader = ReaderWith(("ProtectGanttSheet", "TRUE"));
        service.SetCatalogueReader(reader.Object);
        int before = reader.Invocations.Count(
            invocation => invocation.Method.Name == nameof(IConfigCatalogueReader.Read));

        adapter.RaiseWorkbookActivated();

        int after = reader.Invocations.Count(
            invocation => invocation.Method.Name == nameof(IConfigCatalogueReader.Read));
        Assert.Equal(before + 1, after);
    }

    /// <summary>One activation reconciles exactly once (R5.26 D2, review F1/F5).</summary>
    [Fact]
    public void A_workbook_activation_reconciles_once()
    {
        var adapter = new TestExcelApplicationAdapter { ActiveWorkbook = true };
        var service = Arm(adapter);
        var reconciler = new TestProtectionReconciler();
        service.SetProtectionReconciler(reconciler);
        service.SetChartLocator(new TestChartLocator(Chart()));
        service.SetCatalogueReader(ReaderWith(("ProtectGanttSheet", "TRUE")).Object);

        adapter.RaiseWorkbookActivated();

        _ = Assert.Single(reconciler.Calls);
    }

    /// <summary>One activation republishes the snapshot exactly once (review F1/F5).</summary>
    [Fact]
    public void A_workbook_activation_captures_the_snapshot_once()
    {
        var adapter = new TestExcelApplicationAdapter { ActiveWorkbook = true };
        var ribbon = new Mock<IRibbonUI>();
        var service = Arm(adapter, ribbon: ribbon.Object);
        service.SetProtectionReconciler(new TestProtectionReconciler());
        service.SetChartLocator(new TestChartLocator(Chart()));
        service.SetCatalogueReader(ReaderWith(("ProtectGanttSheet", "TRUE")).Object);
        var capturesBefore = adapter.ActiveWorkbookReads;
        var invalidationsBefore = CountInvalidations(ribbon);

        adapter.RaiseWorkbookActivated();

        Assert.Equal(capturesBefore + 1, adapter.ActiveWorkbookReads);
        Assert.Equal(invalidationsBefore + 1, CountInvalidations(ribbon));
    }

    /// <summary>
    /// The falsifying test for the duplicate subscription (review F1): a real
    /// <see cref="ExcelApplicationAdapter"/> over a mocked Excel event source. If
    /// <c>SubscribeWorkbookStateChanged</c> attaches <c>WorkbookActivate</c> again, one raised
    /// activation runs both handlers and this sees two reads, two reconciles and two refreshes.
    /// </summary>
    [Fact]
    public void One_real_workbook_activate_delivers_one_activation_path()
    {
        RibbonStateService service = RibbonStateService.Instance;
        var application = new Mock<Excel.Application>();
        var events = application.As<Excel.AppEvents_Event>();
        var workbook = new Mock<Excel.Workbook>();
        _ = application.SetupGet(a => a.ActiveWorkbook).Returns(workbook.Object);
        var adapter = new ExcelApplicationAdapter(application.Object);
        var ribbon = new Mock<IRibbonUI>();
        service.SetApplicationAdapter(adapter);
        service.SetRibbon(ribbon.Object);

        var reconciler = new TestProtectionReconciler();
        var reader = ReaderWith(("ProtectGanttSheet", "TRUE"));
        service.SetProtectionReconciler(reconciler);
        service.SetChartLocator(new TestChartLocator(Chart()));
        service.SetCatalogueReader(reader.Object);
        service.Activate();

        int readsBefore = reader.Invocations.Count(
            invocation => invocation.Method.Name == nameof(IConfigCatalogueReader.Read));
        int invalidationsBefore = CountInvalidations(ribbon);
        int reconcilesBefore = reconciler.Calls.Count;

        events.Raise(e => e.WorkbookActivate += null, workbook.Object);

        Assert.Equal(
            readsBefore + 1,
            reader.Invocations.Count(
                invocation => invocation.Method.Name == nameof(IConfigCatalogueReader.Read)));
        Assert.Equal(reconcilesBefore + 1, reconciler.Calls.Count);
        Assert.Equal(invalidationsBefore + 1, CountInvalidations(ribbon));
    }

    [Fact]
    public void A_throwing_reconciler_does_not_escape_the_activation_handler()
    {
        List<string> records = [];
        Mock<IRollingLog> log = new();
        _ = log
            .Setup(m => m.Write(It.IsAny<string>(), It.IsAny<object[]>()))
            .Callback<string, object[]>((_, args) => records.Add(args[0]?.ToString() ?? string.Empty));
        CommandBoundary boundary = new(presenter: _ => { });
        boundary.SetLog(log.Object);

        var adapter = new TestExcelApplicationAdapter { ActiveWorkbook = true };
        var service = Arm(adapter);
        service.SetCommandBoundary(boundary);
        service.SetProtectionReconciler(new TestProtectionReconciler { Throw = true });
        service.SetChartLocator(new TestChartLocator(Chart()));
        service.SetCatalogueReader(ReaderWith(("ProtectGanttSheet", "TRUE")).Object);

        var exception = Record.Exception(adapter.RaiseWorkbookActivated);

        Assert.Null(exception);
        Assert.Contains(
            records,
            record => record.Contains("gantt.protection reconcile failed type=", StringComparison.Ordinal));
    }

    [Fact]
    public void A_reconcile_schedules_no_refresh()
    {
        var adapter = new TestExcelApplicationAdapter { ActiveWorkbook = true };
        var service = Arm(adapter);
        var reconciler = new TestProtectionReconciler();
        service.SetProtectionReconciler(reconciler);
        service.SetChartLocator(new TestChartLocator(Chart()));
        service.SetCatalogueReader(ReaderWith(("ProtectGanttSheet", "TRUE")).Object);

        adapter.RaiseWorkbookActivated();

        Assert.Single(reconciler.Calls);

        // A completed chart pass would mark the render current; activation reconciles without one.
        Assert.False(service.ChartRenderCurrent);
    }

    private static GanttChartRef Chart(char digit = '1') =>
        new(GanttChartId.Parse("C-" + new string(digit, 32)), "Gantt Data", "tblGanttData");

    private static Mock<IConfigCatalogueReader> ReaderWith(params (string Key, string Value)[] settings)
    {
        Dictionary<string, string> map = new(StringComparer.Ordinal);
        foreach ((string key, string value) in settings)
        {
            map[key] = value;
        }

        var reader = new Mock<IConfigCatalogueReader>();
        _ = reader.Setup(r => r.Read()).Returns(ConfigReadOutcome.Ok(
            "wb",
            map,
            GanttStyleRegistry.Empty,
            new Dictionary<string, double>()));
        return reader;
    }

    /// <summary>
    /// Test double that supplies a fixed host application object instead of querying
    /// <c>ExcelDnaUtil.Application</c>. The production probe resolves whichever Excel instance is
    /// running, so a test that used it would pass or fail according to the developer's machine
    /// rather than the code.
    /// </summary>
    private sealed class HostApplicationRibbonStateService(object? hostApplication) : RibbonStateService
    {
        internal override object? ResolveHostApplication() => hostApplication;
    }
}
