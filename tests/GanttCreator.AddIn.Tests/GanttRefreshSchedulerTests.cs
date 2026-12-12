using System.Collections.Concurrent;
using ExcelDna.Integration;
using GanttCreator.AddIn;
using GanttCreator.Core;
using GanttCreator.Office;
using Moq;

namespace GanttCreator.AddIn.Tests;

public sealed class GanttRefreshSchedulerTests
{
    [Fact]
    public void Excel_dna_queue_signature_is_excel_action_to_void()
    {
        System.Reflection.MethodInfo? method =
            typeof(ExcelAsyncUtil).GetMethod(nameof(ExcelAsyncUtil.QueueAsMacro), [typeof(ExcelAction)]);
        Assert.NotNull(method);
        Assert.Equal(typeof(void), method.ReturnType);
        Assert.Equal(typeof(ExcelAction), Assert.Single(method.GetParameters()).ParameterType);
    }

    [Fact]
    public void Constructor_rejects_null_dependencies_and_adapters()
    {
        IExcelApplicationAdapter adapter = Mock.Of<IExcelApplicationAdapter>();
        ISheetChangeAnalyzer analyzer = Mock.Of<ISheetChangeAnalyzer>();
        Action<ExcelAction> queue = _ => { };
        Action refresh = () => { };

        Assert.Throws<ArgumentNullException>(() => new GanttRefreshScheduler(null!, analyzer, queue, refresh));
        Assert.Throws<ArgumentNullException>(() => new GanttRefreshScheduler(adapter, null!, queue, refresh));
        Assert.Throws<ArgumentNullException>(() => new GanttRefreshScheduler(adapter, analyzer, null!, refresh));
        Assert.Throws<ArgumentNullException>(() => new GanttRefreshScheduler(adapter, analyzer, queue, null!));
    }

    [Fact]
    public void Multiple_schedules_coalesce_to_one_macro_refresh()
    {
        using ManualResetEventSlim queuedSignal = new(false);
        using ManualResetEventSlim secondQueueSignal = new(false);
        ConcurrentQueue<ExcelAction> macros = new();
        int queuedCount = 0;
        int refreshCount = 0;
        Action<ExcelAction> queue = macro =>
        {
            macros.Enqueue(macro);
            if (Interlocked.Increment(ref queuedCount) == 1)
            {
                queuedSignal.Set();
            }
            else
            {
                secondQueueSignal.Set();
            }
        };

        using GanttRefreshScheduler scheduler = CreateScheduler(queue, () => Interlocked.Increment(ref refreshCount));
        scheduler.ScheduleCommandRefresh();
        scheduler.ScheduleCommandRefresh();

        Assert.True(queuedSignal.Wait(TimeSpan.FromSeconds(5)), "The debounced macro was not queued before the deadline.");
        Assert.True(macros.TryDequeue(out ExcelAction? macro));
        macro!();
        Assert.Equal(1, Volatile.Read(ref refreshCount));

        // Observe the named macro-queue signal for longer than the debounce
        // window so a stale callback from the superseded timer cannot pass.
        Assert.False(secondQueueSignal.Wait(TimeSpan.FromMilliseconds(500)), "A superseded timer queued a second macro.");
        Assert.Equal(1, Volatile.Read(ref queuedCount));
    }

    [Fact]
    public void Cancelled_queued_macro_does_not_refresh()
    {
        using ManualResetEventSlim queuedSignal = new(false);
        ExcelAction? queuedMacro = null;
        int refreshCount = 0;
        Action<ExcelAction> queue = macro =>
        {
            queuedMacro = macro;
            queuedSignal.Set();
        };

        using GanttRefreshScheduler scheduler = CreateScheduler(queue, () => Interlocked.Increment(ref refreshCount));
        scheduler.ScheduleCommandRefresh();

        Assert.True(queuedSignal.Wait(TimeSpan.FromSeconds(5)), "The debounced macro was not queued before the deadline.");
        scheduler.CancelPendingRefresh();
        Assert.NotNull(queuedMacro);
        queuedMacro!();

        Assert.Equal(0, Volatile.Read(ref refreshCount));
    }

    /// <summary>
    /// The post-command window is shorter than the cell-edit window.
    /// </summary>
    /// <remarks>
    /// A command has already committed its writes, so the only events left to absorb are
    /// its own; waiting the full cell window was 300ms of dead time between the click and
    /// the plot. The relationship is pinned rather than the absolute figure, so tuning
    /// either window stays deliberate.
    /// </remarks>
    [Fact]
    public void The_command_window_is_shorter_than_the_cell_window()
    {
        Assert.True(GanttRefreshScheduler.CommandDebounce > TimeSpan.Zero);
        Assert.True(GanttRefreshScheduler.CommandDebounce < GanttRefreshScheduler.CellDebounce);
    }

    /// <summary>
    /// A command's own cell writes do not restart the longer window, so one click
    /// produces exactly one refresh.
    /// </summary>
    [Fact]
    public void A_command_schedule_absorbs_the_cells_its_own_write_emitted()
    {
        using ManualResetEventSlim queuedSignal = new(false);
        using ManualResetEventSlim secondQueueSignal = new(false);
        ConcurrentQueue<ExcelAction> macros = new();
        Action<string?>? onChanged = null;
        int queuedCount = 0;
        int refreshCount = 0;

        var adapter = new Mock<IExcelApplicationAdapter>();
        _ = adapter
            .Setup(a => a.SubscribeSheetChanged(It.IsAny<Action<string?>>()))
            .Callback<Action<string?>>(handler => onChanged = handler)
            .Returns(Mock.Of<IDisposable>());
        var analyzer = new Mock<ISheetChangeAnalyzer>();
        _ = analyzer.Setup(a => a.ShouldAutoRefresh(It.IsAny<string?>())).Returns(true);

        using GanttRefreshScheduler scheduler = new(
            adapter.Object,
            analyzer.Object,
            macro =>
            {
                macros.Enqueue(macro);
                if (Interlocked.Increment(ref queuedCount) == 1)
                {
                    queuedSignal.Set();
                }
                else
                {
                    secondQueueSignal.Set();
                }
            },
            () => Interlocked.Increment(ref refreshCount));
        scheduler.Activate();

        scheduler.ScheduleCommandRefresh();
        Assert.NotNull(onChanged);
        onChanged!("\"book|Sheet\"!D5");

        Assert.True(queuedSignal.Wait(TimeSpan.FromSeconds(5)), "The command refresh was not queued before the deadline.");
        Assert.True(macros.TryDequeue(out ExcelAction? macro));
        macro!();

        Assert.Equal(1, Volatile.Read(ref refreshCount));
        Assert.Equal(1, Volatile.Read(ref queuedCount));

        // The flag is cleared for the next genuine edit: a cell event after the pass
        // schedules a new refresh rather than being swallowed. Observed through the
        // second signal, because the first signal is already set and would make the wait
        // above pass vacuously.
        onChanged!("\"book|Sheet\"!D5");
        Assert.True(secondQueueSignal.Wait(TimeSpan.FromSeconds(5)), "A later edit did not schedule a refresh.");
        Assert.Equal(2, Volatile.Read(ref queuedCount));
    }

    /// <summary>
    /// ADR-0055 clause 7: while the CHART toggle is off, the RENDER is suspended for both a cell
    /// edit and a command, because either would rebuild the chart over a manual drag. The ribbon
    /// projection is a read of the table, not a rebuild, and is never suspended (owner ruling
    /// 2026-11-27), so the same edit still queues one projection. Unlocking the sheet's CELLS is
    /// deliberately not a suspension: a cell edit is the input an automatic refresh exists to
    /// consume.
    /// </summary>
    [Fact]
    public void An_unlocked_chart_suspends_the_render_but_not_the_projection()
    {
        var preferences = new ProtectionPreferences();
        int queued = 0;
        int rendered = 0;
        int projected = 0;
        ConcurrentQueue<ExcelAction> macros = new();
        Mock<IExcelApplicationAdapter> adapter = new();
        Action<string?>? onChanged = null;
        _ = adapter
            .Setup(a => a.SubscribeSheetChanged(It.IsAny<Action<string?>>()))
            .Callback<Action<string?>>(handler => onChanged = handler)
            .Returns(Mock.Of<IDisposable>());
        Mock<ISheetChangeAnalyzer> analyzer = new();
        _ = analyzer.Setup(a => a.ShouldAutoRefresh(It.IsAny<string?>())).Returns(true);
        using GanttRefreshScheduler scheduler = new(
            adapter.Object,
            analyzer.Object,
            macro =>
            {
                macros.Enqueue(macro);
                _ = Interlocked.Increment(ref queued);
            },
            () => Interlocked.Increment(ref rendered),
            preferences,
            stateRefresh: () => Interlocked.Increment(ref projected));
        scheduler.Activate();

        // Positive control first: with the chart locked both paths render, so the assertions below
        // cannot pass on a harness that simply never queues anything.
        scheduler.ScheduleCommandRefresh();
        Assert.True(
            SpinWait.SpinUntil(() => Volatile.Read(ref queued) == 1, TimeSpan.FromSeconds(5)),
            "With the chart locked, a command did not schedule a refresh.");
        Assert.True(macros.TryDequeue(out ExcelAction? first));
        first!();
        Assert.Equal(1, Volatile.Read(ref rendered));

        // Unlocked: a command schedules nothing, and a cell edit projects without rendering.
        preferences.ChartLocked = false;
        int before = Volatile.Read(ref queued);
        scheduler.ScheduleCommandRefresh();
        onChanged!("\"book|Sheet\"!D5");

        Assert.True(
            SpinWait.SpinUntil(() => Volatile.Read(ref queued) > before, TimeSpan.FromSeconds(5)),
            "An unlocked chart queued nothing for the edit; the projection must still run.");
        Assert.True(macros.TryDequeue(out ExcelAction? projection));
        projection!();
        Assert.Equal(1, Volatile.Read(ref rendered));
        Assert.Equal(1, Volatile.Read(ref projected));

        // Locking the chart again restores the render.
        preferences.ChartLocked = true;
        int beforeRelock = Volatile.Read(ref queued);
        scheduler.ScheduleCommandRefresh();
        Assert.True(
            SpinWait.SpinUntil(() => Volatile.Read(ref queued) > beforeRelock, TimeSpan.FromSeconds(5)),
            "Locking the chart again did not re-enable scheduling.");
        Assert.True(macros.TryDequeue(out ExcelAction? relocked));
        relocked!();
        Assert.Equal(2, Volatile.Read(ref rendered));

        // The cell toggle is not a suspension: the user unlocking cells is choosing to type, and the
        // automatic refresh is exactly what should consume that edit.
        int beforeCells = Volatile.Read(ref queued);
        preferences.CellsUnlocked = true;
        scheduler.ScheduleCommandRefresh();
        Assert.True(
            SpinWait.SpinUntil(() => Volatile.Read(ref queued) > beforeCells, TimeSpan.FromSeconds(5)),
            "Unlocking the cells suspended the automatic refresh; it must not.");
    }

    /// <summary>
    /// R5.20: the persisted switch suspends the RENDER for both scheduling paths, and turning it
    /// back on re-enables them. The ribbon projection is never suspended, so an edit while the
    /// switch is off still queues one projection (owner ruling 2026-11-27). Mirrors the chart-unlock
    /// fact beside it, with the same positive control first.
    /// </summary>
    [Fact]
    public void An_off_switch_suspends_the_render_but_not_the_projection()
    {
        var autoRefresh = new AutoRefreshPreferences();
        int queued = 0;
        int rendered = 0;
        int projected = 0;
        ConcurrentQueue<ExcelAction> macros = new();
        Mock<IExcelApplicationAdapter> adapter = new();
        Action<string?>? onChanged = null;
        _ = adapter
            .Setup(a => a.SubscribeSheetChanged(It.IsAny<Action<string?>>()))
            .Callback<Action<string?>>(handler => onChanged = handler)
            .Returns(Mock.Of<IDisposable>());
        Mock<ISheetChangeAnalyzer> analyzer = new();
        _ = analyzer.Setup(a => a.ShouldAutoRefresh(It.IsAny<string?>())).Returns(true);
        using GanttRefreshScheduler scheduler = new(
            adapter.Object,
            analyzer.Object,
            macro =>
            {
                macros.Enqueue(macro);
                _ = Interlocked.Increment(ref queued);
            },
            () => Interlocked.Increment(ref rendered),
            preferences: null,
            autoRefresh,
            stateRefresh: () => Interlocked.Increment(ref projected));
        scheduler.Activate();

        scheduler.ScheduleCommandRefresh();
        Assert.True(
            SpinWait.SpinUntil(() => Volatile.Read(ref queued) == 1, TimeSpan.FromSeconds(5)),
            "With the switch on, a command did not schedule a refresh.");
        Assert.True(macros.TryDequeue(out ExcelAction? first));
        first!();
        Assert.Equal(1, Volatile.Read(ref rendered));

        autoRefresh.AutoRefreshEnabled = false;
        int before = Volatile.Read(ref queued);
        scheduler.ScheduleCommandRefresh();
        onChanged!("\"book|Sheet\"!D5");

        Assert.True(
            SpinWait.SpinUntil(() => Volatile.Read(ref queued) > before, TimeSpan.FromSeconds(5)),
            "The switch-off edit queued nothing; the projection must still run.");
        Assert.True(macros.TryDequeue(out ExcelAction? projection));
        projection!();
        Assert.Equal(1, Volatile.Read(ref rendered));
        Assert.Equal(1, Volatile.Read(ref projected));

        autoRefresh.AutoRefreshEnabled = true;
        int beforeOn = Volatile.Read(ref queued);
        scheduler.ScheduleCommandRefresh();
        Assert.True(
            SpinWait.SpinUntil(() => Volatile.Read(ref queued) > beforeOn, TimeSpan.FromSeconds(5)),
            "Turning the switch back on did not re-enable scheduling.");
        Assert.True(macros.TryDequeue(out ExcelAction? backOn));
        backOn!();
        Assert.Equal(2, Volatile.Read(ref rendered));
    }

    /// <summary>
    /// R5.20: the two suspensions compose. An off switch keeps scheduling quiet even when the
    /// chart is locked, and unlocking the chart does not resurrect it.
    /// </summary>
    [Fact]
    public void The_switch_and_the_chart_lock_compose_independently()
    {
        var preferences = new ProtectionPreferences();
        var autoRefresh = new AutoRefreshPreferences { AutoRefreshEnabled = false };
        int queued = 0;
        using GanttRefreshScheduler scheduler = new(
            Mock.Of<IExcelApplicationAdapter>(),
            Mock.Of<ISheetChangeAnalyzer>(),
            _ => Interlocked.Increment(ref queued),
            () => { },
            preferences,
            autoRefresh);

        scheduler.ScheduleCommandRefresh();
        Assert.False(
            SpinWait.SpinUntil(() => Volatile.Read(ref queued) > 0, TimeSpan.FromMilliseconds(400)),
            "An off switch queued a refresh with the chart locked.");

        preferences.ChartLocked = false;
        scheduler.ScheduleCommandRefresh();
        Assert.Equal(0, Volatile.Read(ref queued));

        autoRefresh.AutoRefreshEnabled = true;
        scheduler.ScheduleCommandRefresh();
        Assert.False(
            SpinWait.SpinUntil(() => Volatile.Read(ref queued) > 0, TimeSpan.FromMilliseconds(400)),
            "An unlocked chart scheduled a refresh once the switch was on; the lock must still suspend.");

        preferences.ChartLocked = true;
        scheduler.ScheduleCommandRefresh();
        Assert.True(
            SpinWait.SpinUntil(() => Volatile.Read(ref queued) > 0, TimeSpan.FromSeconds(5)),
            "Both suspensions lifted and the command still did not schedule.");
    }

    /// <summary>
    /// R5.23: a burst that touched the Type column heals before the projection, and the heal
    /// runs while the render is suspended. A burst that did not touch Type projects only.
    /// </summary>
    [Fact]
    public void A_type_change_heals_before_the_projection_while_suspended()
    {
        var autoRefresh = new AutoRefreshPreferences();
        var order = new List<string>();
        ConcurrentQueue<ExcelAction> macros = new();
        Mock<IExcelApplicationAdapter> adapter = new();
        Action<string?>? onChanged = null;
        _ = adapter
            .Setup(a => a.SubscribeSheetChanged(It.IsAny<Action<string?>>()))
            .Callback<Action<string?>>(handler => onChanged = handler)
            .Returns(Mock.Of<IDisposable>());
        Mock<ISheetChangeAnalyzer> analyzer = new();
        _ = analyzer.Setup(a => a.ShouldAutoRefresh(It.IsAny<string?>())).Returns(true);
        _ = analyzer
            .Setup(a => a.IsTypeColumnChange(It.IsAny<string?>()))
            .Returns((string? address) =>
                address is not null && address.EndsWith("C5", StringComparison.Ordinal));
        using GanttRefreshScheduler scheduler = new(
            adapter.Object,
            analyzer.Object,
            macro => macros.Enqueue(macro),
            () => order.Add("render"),
            preferences: null,
            autoRefresh,
            stateRefresh: () => order.Add("project"),
            typeHeal: _ => order.Add("heal"));
        scheduler.Activate();
        autoRefresh.AutoRefreshEnabled = false;

        onChanged!("\"book|Sheet\"!C5");
        Assert.True(
            SpinWait.SpinUntil(() => !macros.IsEmpty, TimeSpan.FromSeconds(5)),
            "The Type burst queued nothing.");
        Assert.True(macros.TryDequeue(out ExcelAction? typeMacro));
        typeMacro!();

        Assert.Equal(["heal", "project"], order);

        onChanged!("\"book|Sheet\"!D5");
        Assert.True(
            SpinWait.SpinUntil(() => !macros.IsEmpty, TimeSpan.FromSeconds(5)),
            "The non-Type burst queued nothing.");
        Assert.True(macros.TryDequeue(out ExcelAction? plainMacro));
        plainMacro!();

        Assert.Equal(["heal", "project", "project"], order);
    }

    /// <summary>
    /// R5.23: a Type burst still heals when no projection is wired. The guard that skips a
    /// suspended burst exists for the projection; the heal is not a projection.
    /// </summary>
    [Fact]
    public void A_type_change_heals_when_no_projection_is_wired()
    {
        var autoRefresh = new AutoRefreshPreferences { AutoRefreshEnabled = false };
        int healed = 0;
        ConcurrentQueue<ExcelAction> macros = new();
        Mock<IExcelApplicationAdapter> adapter = new();
        Action<string?>? onChanged = null;
        _ = adapter
            .Setup(a => a.SubscribeSheetChanged(It.IsAny<Action<string?>>()))
            .Callback<Action<string?>>(handler => onChanged = handler)
            .Returns(Mock.Of<IDisposable>());
        Mock<ISheetChangeAnalyzer> analyzer = new();
        _ = analyzer.Setup(a => a.ShouldAutoRefresh(It.IsAny<string?>())).Returns(true);
        _ = analyzer.Setup(a => a.IsTypeColumnChange(It.IsAny<string?>())).Returns(true);
        using GanttRefreshScheduler scheduler = new(
            adapter.Object,
            analyzer.Object,
            macros.Enqueue,
            () => { },
            preferences: null,
            autoRefresh,
            trace: null,
            stateRefresh: null,
            typeHeal: _ => healed++);
        scheduler.Activate();

        Assert.NotNull(onChanged);
        onChanged!("\"book|Sheet\"!C5");
        Assert.True(
            SpinWait.SpinUntil(() => !macros.IsEmpty, TimeSpan.FromSeconds(5)),
            "The Type burst queued nothing.");
        Assert.True(macros.TryDequeue(out ExcelAction? macro));
        macro!();

        Assert.Equal(1, healed);
    }

    /// <summary>
    /// R5.20: the production constructor must hand the process-wide switch to the pipeline, or the
    /// ribbon's toggle writes a value the scheduler never reads and every other test still passes.
    /// </summary>
    [Fact]
    public void The_production_constructor_tracks_the_shared_switch()
    {
        using GanttRefreshScheduler scheduler = new(
            Mock.Of<IExcelApplicationAdapter>(),
            Mock.Of<ISheetChangeAnalyzer>());

        // Identity only: the singleton's VALUE is session state other test classes mutate, so
        // asserting it here would make this fact depend on collection ordering.
        Assert.Same(AutoRefreshPreferences.Shared, scheduler.GetAutoRefreshSource());
    }

    /// <summary>
    /// The first-change window is shorter than the burst window, and shorter than nothing else's
    /// ordering violates. Pinned as a relationship rather than an absolute figure so tuning either
    /// window stays deliberate.
    /// </summary>
    [Fact]
    public void The_single_cell_window_is_shorter_than_the_burst_window()
    {
        Assert.True(GanttRefreshScheduler.SingleCellDebounce > TimeSpan.Zero);
        Assert.True(GanttRefreshScheduler.SingleCellDebounce < GanttRefreshScheduler.CellDebounce);
        Assert.True(GanttRefreshScheduler.CommandDebounce < GanttRefreshScheduler.SingleCellDebounce);
    }

    /// <summary>
    /// A lone cell edit asks for the short window.
    /// </summary>
    /// <remarks>
    /// The assertion is on the due time the scheduler REQUESTED, not on when a callback arrived. The
    /// first version polled wall-clock arrival against a 250 ms deadline and failed once in
    /// `verify-quick` while the machine was also running the analyzer and script gates: a correct
    /// 100 ms timer arrived at 279 ms under load. A test of a timer policy must not depend on the
    /// scheduler thread being prompt.
    /// </remarks>
    [Fact]
    public void A_single_cell_change_is_queued_on_the_short_window()
    {
        Action<string?>? onChanged = null;
        List<int> requested = [];
        Mock<IExcelApplicationAdapter> adapter = new();
        _ = adapter
            .Setup(a => a.SubscribeSheetChanged(It.IsAny<Action<string?>>()))
            .Callback<Action<string?>>(handler => onChanged = handler)
            .Returns(Mock.Of<IDisposable>());
        Mock<ISheetChangeAnalyzer> analyzer = new();
        _ = analyzer.Setup(a => a.ShouldAutoRefresh(It.IsAny<string?>())).Returns(true);
        using GanttRefreshScheduler scheduler = new(
            adapter.Object,
            analyzer.Object,
            _ => { },
            () => { },
            preferences: null,
            autoRefresh: null,
            trace: null,
            timerFactory: (milliseconds, _) =>
            {
                requested.Add(milliseconds);
                return new System.Threading.Timer(_ => { }, null, Timeout.Infinite, Timeout.Infinite);
            });
        scheduler.Activate();

        Assert.NotNull(onChanged);
        onChanged!("\"book|Sheet\"!D5");

        int only = Assert.Single(requested);
        Assert.Equal((int)GanttRefreshScheduler.SingleCellDebounce.TotalMilliseconds, only);
    }

    /// <summary>
    /// Disposing the scheduler stops the real timer, so no callback survives to marshal into Excel.
    /// </summary>
    /// <remarks>
    /// This is the isolation race observed on 2026-11-30: the test host crashed inside
    /// `ExcelAsyncUtil.QueueAsMacro` because a debounce callback fired after the scheduler had been
    /// disposed. `Timer.Dispose()` documents that a callback it already queued can still run; the
    /// scheduler uses `Dispose(WaitHandle)`, which signals only once every queued callback has
    /// completed. The assertion is a bounded wait for a negative, so it does not depend on the
    /// scheduler thread being prompt: once `Dispose` has returned, no callback can reach the queue.
    /// </remarks>
    [Fact]
    public async Task Dispose_stops_a_pending_timer_before_it_can_marshal()
    {
        int queued = 0;

        for (int attempt = 0; attempt < 10; attempt++)
        {
            using GanttRefreshScheduler scheduler = new(
                Mock.Of<IExcelApplicationAdapter>(),
                Mock.Of<ISheetChangeAnalyzer>(),
                _ => Interlocked.Increment(ref queued),
                () => { });
            scheduler.ScheduleCommandRefresh();

            // Dispose immediately: a burst is armed and must not outlive the scheduler.
            scheduler.Dispose();
        }

        // Ten command windows is long enough that a surviving callback from any attempt would have
        // marshalled; after a completed Dispose nothing can.
        await Task.Delay(GanttRefreshScheduler.CommandDebounce * 10);

        Assert.Equal(0, Volatile.Read(ref queued));
    }

    /// <summary>
    /// The second change in the same burst escalates to the burst window.
    /// </summary>
    /// <remarks>
    /// This is the half that keeps a paste coalescing into one render. Both changes are raised
    /// back to back, so the short timer cannot have fired between them.
    /// </remarks>
    [Fact]
    public void A_second_change_in_the_same_burst_escalates_to_the_burst_window()
    {
        Action<string?>? onChanged = null;
        List<int> requested = [];
        Mock<IExcelApplicationAdapter> adapter = new();
        _ = adapter
            .Setup(a => a.SubscribeSheetChanged(It.IsAny<Action<string?>>()))
            .Callback<Action<string?>>(handler => onChanged = handler)
            .Returns(Mock.Of<IDisposable>());
        Mock<ISheetChangeAnalyzer> analyzer = new();
        _ = analyzer.Setup(a => a.ShouldAutoRefresh(It.IsAny<string?>())).Returns(true);
        using GanttRefreshScheduler scheduler = new(
            adapter.Object,
            analyzer.Object,
            _ => { },
            () => { },
            preferences: null,
            autoRefresh: null,
            trace: null,
            timerFactory: (milliseconds, _) =>
            {
                requested.Add(milliseconds);
                return new System.Threading.Timer(_ => { }, null, Timeout.Infinite, Timeout.Infinite);
            });
        scheduler.Activate();

        Assert.NotNull(onChanged);
        onChanged!("\"book|Sheet\"!D5");
        onChanged!("\"book|Sheet\"!D6");

        // Two requests, in order: the short window first, then the burst window that replaces it.
        // This is the load-bearing half - a scheduler that ignored the escalation would ask for the
        // short window twice and a paste would render several times.
        Assert.Equal(2, requested.Count);
        Assert.Equal((int)GanttRefreshScheduler.SingleCellDebounce.TotalMilliseconds, requested[0]);
        Assert.Equal((int)GanttRefreshScheduler.CellDebounce.TotalMilliseconds, requested[1]);
    }

    /// <summary>
    /// A cell burst reports the analyzer cost it paid before the debounce and the target that was
    /// scheduled, because neither is visible in the pipeline's own timings.
    /// </summary>
    [Fact]
    public void A_cell_burst_traces_detect_cost_and_the_scheduled_target()
    {
        Action<string?>? onChanged = null;
        List<string> lines = [];
        ConcurrentQueue<ExcelAction> macros = new();
        int analyzerCalls = 0;
        Mock<IExcelApplicationAdapter> adapter = new();
        _ = adapter
            .Setup(a => a.SubscribeSheetChanged(It.IsAny<Action<string?>>()))
            .Callback<Action<string?>>(handler => onChanged = handler)
            .Returns(Mock.Of<IDisposable>());
        Mock<ISheetChangeAnalyzer> analyzer = new();
        _ = analyzer
            .Setup(a => a.ShouldAutoRefresh(It.IsAny<string?>()))
            .Callback(() => analyzerCalls++)
            .Returns(true);
        using GanttRefreshScheduler scheduler = new(
            adapter.Object,
            analyzer.Object,
            macros.Enqueue,
            () => { },
            preferences: null,
            autoRefresh: null,
            trace: line => lines.Add(line));
        scheduler.Activate();

        Assert.NotNull(onChanged);
        onChanged!("\"Book|Sheet1\"!D5");
        onChanged!("\"Book|Sheet1\"!D6");

        Assert.True(
            SpinWait.SpinUntil(() => macros.Count == 1, TimeSpan.FromSeconds(5)),
            "The burst did not queue a pass.");
        Assert.True(macros.TryDequeue(out ExcelAction? macro));
        macro!();

        string line = Assert.Single(lines);
        Assert.Contains("gantt.refresh detect source=cell", line, StringComparison.Ordinal);
        Assert.Contains("events=2", line, StringComparison.Ordinal);
        Assert.Contains("detectms=", line, StringComparison.Ordinal);
        Assert.Contains("queuedms=", line, StringComparison.Ordinal);
        Assert.Contains("scheduled=\"Book|Sheet1\"", line, StringComparison.Ordinal);
        Assert.Equal(2, analyzerCalls);
    }

    /// <summary>
    /// A command pass reports zero analysed events and no cell target, so a reader can tell the two
    /// scheduling paths apart in the log.
    /// </summary>
    [Fact]
    public void A_command_refresh_traces_zero_detect_events()
    {
        List<string> lines = [];
        ConcurrentQueue<ExcelAction> macros = new();
        using GanttRefreshScheduler scheduler = new(
            Mock.Of<IExcelApplicationAdapter>(),
            Mock.Of<ISheetChangeAnalyzer>(),
            macros.Enqueue,
            () => { },
            preferences: null,
            autoRefresh: null,
            trace: line => lines.Add(line));

        scheduler.ScheduleCommandRefresh();
        Assert.True(
            SpinWait.SpinUntil(() => macros.Count == 1, TimeSpan.FromSeconds(5)),
            "The command did not queue a pass.");
        Assert.True(macros.TryDequeue(out ExcelAction? macro));
        macro!();

        string line = Assert.Single(lines);
        Assert.Contains("gantt.refresh detect source=command events=0", line, StringComparison.Ordinal);
        Assert.Contains("detectms=0 ", line, StringComparison.Ordinal);
        Assert.Contains("scheduled=\"\"", line, StringComparison.Ordinal);
    }

    /// <summary>
    /// The chart captured when the change happened is transported to the chart-aware refresh
    /// (ADR-0078 D7).
    /// </summary>
    /// <remarks>
    /// The capture happens at event time because the pass runs after the debounce, by which time
    /// the user may already be looking at a different sheet. Two claims are load-bearing: the
    /// captured chart reaches the chart-aware delegate instead of the parameterless refresh, and a
    /// change the analyzer cannot place still uses that delegate with <see langword="null"/> rather
    /// than falling back to a first-match pass.
    /// </remarks>
    [Fact]
    public void The_chart_captured_at_change_time_reaches_the_chart_aware_refresh()
    {
        GanttChartRef chart = new(GanttChartId.New(), "Gantt Data (2)", "tblGanttData_2");
        GanttChartRef? expected = chart;
        GanttChartRef? transported = chart;
        bool? transportHadValue = null;
        int captures = 0;
        int plainRefreshes = 0;
        Action<string?>? onChanged = null;
        ConcurrentQueue<ExcelAction> macros = new();

        Mock<IExcelApplicationAdapter> adapter = new();
        _ = adapter
            .Setup(a => a.SubscribeSheetChanged(It.IsAny<Action<string?>>()))
            .Callback<Action<string?>>(handler => onChanged = handler)
            .Returns(Mock.Of<IDisposable>());
        Mock<ISheetChangeAnalyzer> analyzer = new();
        _ = analyzer.Setup(a => a.ShouldAutoRefresh(It.IsAny<string?>())).Returns(true);
        _ = analyzer
            .Setup(a => a.ResolveChangedChart(It.IsAny<string?>()))
            .Returns(() => expected)
            .Callback(() => captures++);
        _ = analyzer
            .Setup(a => a.ChartStillExists(It.IsAny<GanttChartRef>()))
            .Returns(true);

        using GanttRefreshScheduler scheduler = new(
            adapter.Object,
            analyzer.Object,
            macros.Enqueue,
            () => Interlocked.Increment(ref plainRefreshes),
            chartRefresh: value =>
            {
                transported = value;
                transportHadValue = value is not null;
            });
        scheduler.Activate();

        Assert.NotNull(onChanged);
        onChanged!("\"Book|Gantt Data (2)\"!D5");

        Assert.True(
            SpinWait.SpinUntil(() => macros.Count == 1, TimeSpan.FromSeconds(5)),
            "The chart burst queued nothing.");
        Assert.True(macros.TryDequeue(out ExcelAction? first));
        first!();

        Assert.Equal(chart, transported);
        Assert.Equal(1, captures);
        Assert.Equal(0, plainRefreshes);

        // Plan §13.3: a change that captures no chart is a workbook-level burst and is DROPPED.
        // The pass that used to re-render — and re-protect — the workbook's first chart no longer
        // runs, so the transported chart is still the first burst's and no plain pass is used.
        expected = null;
        onChanged!("\"Book|Gantt Data (2)\"!D6");

        Assert.True(
            SpinWait.SpinUntil(() => macros.Count == 1, TimeSpan.FromSeconds(5)),
            "The second burst queued nothing.");
        Assert.True(macros.TryDequeue(out ExcelAction? second));
        second!();

        Assert.Equal(chart, transported);
        Assert.True(transportHadValue);
        Assert.Equal(2, captures);
        Assert.Equal(0, plainRefreshes);
    }

    /// <summary>
    /// A captured chart deleted inside the debounce window drops the pass instead of re-targeting it
    /// at whichever chart now answers the same sheet name (ADR-0078 D7).
    /// </summary>
    [Fact]
    public void A_pass_for_a_deleted_chart_is_dropped_and_traced()
    {
        GanttChartRef chart = new(GanttChartId.New(), "Gantt Data (2)", "tblGanttData_2");
        Action<string?>? onChanged = null;
        ConcurrentQueue<ExcelAction> macros = new();
        List<string> lines = [];
        int chartRefreshes = 0;
        int plainRefreshes = 0;

        Mock<IExcelApplicationAdapter> adapter = new();
        _ = adapter
            .Setup(a => a.SubscribeSheetChanged(It.IsAny<Action<string?>>()))
            .Callback<Action<string?>>(handler => onChanged = handler)
            .Returns(Mock.Of<IDisposable>());
        Mock<ISheetChangeAnalyzer> analyzer = new();
        _ = analyzer.Setup(a => a.ShouldAutoRefresh(It.IsAny<string?>())).Returns(true);
        _ = analyzer.Setup(a => a.ResolveChangedChart(It.IsAny<string?>())).Returns(chart);
        _ = analyzer.Setup(a => a.ChartStillExists(It.IsAny<GanttChartRef>())).Returns(false);

        using GanttRefreshScheduler scheduler = new(
            adapter.Object,
            analyzer.Object,
            macros.Enqueue,
            () => Interlocked.Increment(ref plainRefreshes),
            trace: line => lines.Add(line),
            chartRefresh: _ => chartRefreshes++);
        scheduler.Activate();

        Assert.NotNull(onChanged);
        onChanged!("\"Book|Gantt Data (2)\"!D5");

        Assert.True(
            SpinWait.SpinUntil(() => macros.Count == 1, TimeSpan.FromSeconds(5)),
            "The deleted-chart burst queued nothing.");
        Assert.True(macros.TryDequeue(out ExcelAction? macro));
        macro!();

        Assert.Equal(0, chartRefreshes);
        Assert.Equal(0, plainRefreshes);
        Assert.Contains(
            lines,
            line => line.Contains("gantt.refresh drop reason=chart-deleted", StringComparison.Ordinal));
    }

    /// <summary>
    /// A command-scheduled pass renders the chart the command named (ADR-0078 D7).
    /// </summary>
    /// <remarks>
    /// Owner report 2026-11-30: the command path wrote <see langword="null"/> into the pending
    /// chart, so every coalesced pass ran the historical first-match refresh and rebuilt the
    /// workbook's first chart. The live log shows it as alternating shape counts — automatic passes
    /// writing the first chart's 95 shapes while the manual Refresh on the same sheet wrote the
    /// secondary chart's 88. This is the regression test for that exact substitution.
    /// </remarks>
    [Fact]
    public void A_command_scheduled_pass_renders_the_chart_it_names()
    {
        GanttChartRef chart = new(GanttChartId.New(), "Gantt Data (2)", "tblGanttData_2");
        GanttChartRef? transported = null;
        int chartRefreshes = 0;
        int plainRefreshes = 0;
        ConcurrentQueue<ExcelAction> macros = new();

        Mock<ISheetChangeAnalyzer> analyzer = new();
        _ = analyzer.Setup(a => a.ChartStillExists(It.IsAny<GanttChartRef>())).Returns(true);

        using GanttRefreshScheduler scheduler = new(
            Mock.Of<IExcelApplicationAdapter>(),
            analyzer.Object,
            macros.Enqueue,
            () => Interlocked.Increment(ref plainRefreshes),
            chartRefresh: value =>
            {
                chartRefreshes++;
                transported = value;
            });

        scheduler.ScheduleCommandRefresh(chart);

        Assert.True(
            SpinWait.SpinUntil(() => macros.Count == 1, TimeSpan.FromSeconds(5)),
            "The command-scheduled burst queued nothing.");
        Assert.True(macros.TryDequeue(out ExcelAction? macro));
        macro!();

        Assert.Equal(chart, transported);
        Assert.Equal(1, chartRefreshes);
        Assert.Equal(0, plainRefreshes);

        // The command named the chart, so no second locator sweep is paid for it.
        analyzer.Verify(a => a.ResolveActiveChart(), Times.Never);
    }

    /// <summary>
    /// A command that cannot name its chart still renders the active chart rather than the first one.
    /// </summary>
    [Fact]
    public void A_command_scheduled_pass_resolves_the_active_chart_when_none_is_named()
    {
        GanttChartRef chart = new(GanttChartId.New(), "Gantt Data (2)", "tblGanttData_2");
        GanttChartRef? transported = null;
        int plainRefreshes = 0;
        ConcurrentQueue<ExcelAction> macros = new();

        Mock<ISheetChangeAnalyzer> analyzer = new();
        _ = analyzer.Setup(a => a.ResolveActiveChart()).Returns(chart);
        _ = analyzer.Setup(a => a.ChartStillExists(It.IsAny<GanttChartRef>())).Returns(true);

        using GanttRefreshScheduler scheduler = new(
            Mock.Of<IExcelApplicationAdapter>(),
            analyzer.Object,
            macros.Enqueue,
            () => Interlocked.Increment(ref plainRefreshes),
            chartRefresh: value => transported = value);

        scheduler.ScheduleCommandRefresh();

        Assert.True(
            SpinWait.SpinUntil(() => macros.Count == 1, TimeSpan.FromSeconds(5)),
            "The command-scheduled burst queued nothing.");
        Assert.True(macros.TryDequeue(out ExcelAction? macro));
        macro!();

        Assert.Equal(chart, transported);
        Assert.Equal(0, plainRefreshes);
    }

    /// <summary>
    /// With no chart to name, the burst is dropped rather than rendering the first chart.
    /// </summary>
    /// <remarks>
    /// Plan §13.3. The historical first-match pass is deleted: a burst that captured no chart is a
    /// workbook-level change, and rendering the workbook's FIRST chart repainted — and re-protected
    /// — a sheet the user was not looking at (owner report 2026-11-30). The ribbon projection still
    /// runs; only the render is dropped.
    /// </remarks>
    [Fact]
    public void A_command_scheduled_pass_with_no_resolvable_chart_is_dropped()
    {
        GanttChartRef? transported = null;
        bool chartRefreshed = false;
        int plainRefreshes = 0;
        ConcurrentQueue<ExcelAction> macros = new();

        Mock<ISheetChangeAnalyzer> analyzer = new();
        _ = analyzer.Setup(a => a.ResolveActiveChart()).Returns((GanttChartRef?)null);

        using GanttRefreshScheduler scheduler = new(
            Mock.Of<IExcelApplicationAdapter>(),
            analyzer.Object,
            macros.Enqueue,
            () => Interlocked.Increment(ref plainRefreshes),
            chartRefresh: value =>
            {
                chartRefreshed = true;
                transported = value;
            });

        scheduler.ScheduleCommandRefresh();

        Assert.True(
            SpinWait.SpinUntil(() => macros.Count == 1, TimeSpan.FromSeconds(5)),
            "The command-scheduled burst queued nothing.");
        Assert.True(macros.TryDequeue(out ExcelAction? macro));
        macro!();

        Assert.False(chartRefreshed, "A burst with no chart must not render the first chart.");
        Assert.Null(transported);
        Assert.Equal(0, plainRefreshes);
    }

    /// <summary>CR05a: edits accepted for two charts inside one debounce window each keep
    /// their own pending burst; navigation between them cancels neither.</summary>
    [Fact]
    public void Edits_for_two_charts_in_one_window_each_render_their_own_chart()
    {
        GanttChartRef chartA = new(GanttChartId.New(), "SheetA", "tblGanttData");
        GanttChartRef chartB = new(GanttChartId.New(), "SheetB", "tblGanttData_2");
        var rendered = new List<GanttChartRef>();
        Action<string?>? onChanged = null;
        ConcurrentQueue<ExcelAction> macros = new();

        Mock<IExcelApplicationAdapter> adapter = new();
        _ = adapter
            .Setup(a => a.SubscribeSheetChanged(It.IsAny<Action<string?>>()))
            .Callback<Action<string?>>(handler => onChanged = handler)
            .Returns(Mock.Of<IDisposable>());
        Mock<ISheetChangeAnalyzer> analyzer = new();
        _ = analyzer.Setup(a => a.ShouldAutoRefresh(It.IsAny<string?>())).Returns(true);
        _ = analyzer
            .Setup(a => a.ResolveChangedChart(It.IsAny<string?>()))
            .Returns((string? address) => address is not null && address.Contains("SheetB", StringComparison.Ordinal) ? chartB : chartA);
        _ = analyzer.Setup(a => a.ChartStillExists(It.IsAny<GanttChartRef>())).Returns(true);

        using GanttRefreshScheduler scheduler = new(
            adapter.Object,
            analyzer.Object,
            macros.Enqueue,
            () => { },
            chartRefresh: chart => rendered.Add(chart));
        scheduler.Activate();

        Assert.NotNull(onChanged);
        onChanged!("\"Book|SheetA\"!D5");
        onChanged!("\"Book|SheetB\"!D5");
        onChanged!("\"Book|SheetA\"!D6");

        Assert.True(
            SpinWait.SpinUntil(() => macros.Count == 1, TimeSpan.FromSeconds(5)),
            "The two-chart burst queued nothing.");
        Assert.True(macros.TryDequeue(out ExcelAction? macro));
        macro!();

        Assert.Equal([chartA, chartB], rendered);
    }

    /// <summary>CR05a: a Type edit heals the chart captured at edit time, passed explicitly.</summary>
    [Fact]
    public void A_type_edit_heals_the_captured_chart()
    {
        GanttChartRef chartA = new(GanttChartId.New(), "SheetA", "tblGanttData");
        GanttChartRef? healedChart = null;
        Action<string?>? onChanged = null;
        ConcurrentQueue<ExcelAction> macros = new();

        Mock<IExcelApplicationAdapter> adapter = new();
        _ = adapter
            .Setup(a => a.SubscribeSheetChanged(It.IsAny<Action<string?>>()))
            .Callback<Action<string?>>(handler => onChanged = handler)
            .Returns(Mock.Of<IDisposable>());
        Mock<ISheetChangeAnalyzer> analyzer = new();
        _ = analyzer.Setup(a => a.ShouldAutoRefresh(It.IsAny<string?>())).Returns(true);
        _ = analyzer.Setup(a => a.ResolveChangedChart(It.IsAny<string?>())).Returns(chartA);
        _ = analyzer.Setup(a => a.ChartStillExists(It.IsAny<GanttChartRef>())).Returns(true);
        _ = analyzer.Setup(a => a.IsTypeColumnChange(It.IsAny<string?>())).Returns(true);

        using GanttRefreshScheduler scheduler = new(
            adapter.Object,
            analyzer.Object,
            macros.Enqueue,
            () => { },
            typeHeal: chart => healedChart = chart,
            chartRefresh: _ => { });
        scheduler.Activate();

        Assert.NotNull(onChanged);
        onChanged!("\"Book|SheetA\"!C5");

        Assert.True(
            SpinWait.SpinUntil(() => macros.Count == 1, TimeSpan.FromSeconds(5)),
            "The Type burst queued nothing.");
        Assert.True(macros.TryDequeue(out ExcelAction? macro));
        macro!();

        Assert.Equal(chartA, healedChart);
    }

    /// <summary>CR05a: a chart deleted inside the debounce window is dropped before heal
    /// as well as before render; no heal write lands anywhere.</summary>
    [Fact]
    public void A_deleted_chart_is_dropped_before_the_type_heal()
    {
        GanttChartRef chartA = new(GanttChartId.New(), "SheetA", "tblGanttData");
        int heals = 0;
        int renders = 0;
        var lines = new List<string>();
        Action<string?>? onChanged = null;
        ConcurrentQueue<ExcelAction> macros = new();

        Mock<IExcelApplicationAdapter> adapter = new();
        _ = adapter
            .Setup(a => a.SubscribeSheetChanged(It.IsAny<Action<string?>>()))
            .Callback<Action<string?>>(handler => onChanged = handler)
            .Returns(Mock.Of<IDisposable>());
        Mock<ISheetChangeAnalyzer> analyzer = new();
        _ = analyzer.Setup(a => a.ShouldAutoRefresh(It.IsAny<string?>())).Returns(true);
        _ = analyzer.Setup(a => a.ResolveChangedChart(It.IsAny<string?>())).Returns(chartA);
        _ = analyzer.Setup(a => a.ChartStillExists(It.IsAny<GanttChartRef>())).Returns(false);
        _ = analyzer.Setup(a => a.IsTypeColumnChange(It.IsAny<string?>())).Returns(true);

        using GanttRefreshScheduler scheduler = new(
            adapter.Object,
            analyzer.Object,
            macros.Enqueue,
            () => { },
            trace: line => lines.Add(line),
            typeHeal: _ => heals++,
            chartRefresh: _ => renders++);
        scheduler.Activate();

        Assert.NotNull(onChanged);
        onChanged!("\"Book|SheetA\"!C5");

        Assert.True(
            SpinWait.SpinUntil(() => macros.Count == 1, TimeSpan.FromSeconds(5)),
            "The deleted-chart Type burst queued nothing.");
        Assert.True(macros.TryDequeue(out ExcelAction? macro));
        macro!();

        Assert.Equal(0, heals);
        Assert.Equal(0, renders);
        Assert.Contains(
            lines,
            line => line.Contains("gantt.refresh drop reason=chart-deleted", StringComparison.Ordinal));
    }

    /// <summary>CR05a: a command's pending burst suppresses only its own chart's writes,
    /// never a genuine change to another chart.</summary>
    [Fact]
    public void A_command_burst_does_not_suppress_a_genuine_change_to_another_chart()
    {
        GanttChartRef chartA = new(GanttChartId.New(), "SheetA", "tblGanttData");
        GanttChartRef chartB = new(GanttChartId.New(), "SheetB", "tblGanttData_2");
        var rendered = new List<GanttChartRef>();
        Action<string?>? onChanged = null;
        ConcurrentQueue<ExcelAction> macros = new();

        Mock<IExcelApplicationAdapter> adapter = new();
        _ = adapter
            .Setup(a => a.SubscribeSheetChanged(It.IsAny<Action<string?>>()))
            .Callback<Action<string?>>(handler => onChanged = handler)
            .Returns(Mock.Of<IDisposable>());
        Mock<ISheetChangeAnalyzer> analyzer = new();
        _ = analyzer.Setup(a => a.ShouldAutoRefresh(It.IsAny<string?>())).Returns(true);
        _ = analyzer
            .Setup(a => a.ResolveChangedChart(It.IsAny<string?>()))
            .Returns((string? address) => address is not null && address.Contains("SheetB", StringComparison.Ordinal) ? chartB : chartA);
        _ = analyzer.Setup(a => a.ChartStillExists(It.IsAny<GanttChartRef>())).Returns(true);

        using GanttRefreshScheduler scheduler = new(
            adapter.Object,
            analyzer.Object,
            macros.Enqueue,
            () => { },
            chartRefresh: chart => rendered.Add(chart));
        scheduler.Activate();

        scheduler.ScheduleCommandRefresh(chartA);
        Assert.NotNull(onChanged);
        onChanged!("\"Book|SheetA\"!D5");
        onChanged!("\"Book|SheetB\"!D5");

        Assert.True(
            SpinWait.SpinUntil(() => macros.Count == 1, TimeSpan.FromSeconds(5)),
            "The command-plus-genuine burst queued nothing.");
        Assert.True(macros.TryDequeue(out ExcelAction? macro));
        macro!();

        Assert.Equal([chartA, chartB], rendered);
    }

    /// <summary>CR05b: a workbook switch between burst acceptance and macro execution drops
    /// the burst whole — no Type heal, no render, no retargeting (ARCHITECTURE §1 proof 1-2).</summary>
    [Fact]
    public void A_workbook_switch_before_the_macro_drops_the_burst_without_heal_or_render()
    {
        GanttChartRef chartA = new(GanttChartId.New(), "SheetA", "tblGanttData");
        int generation = 1;
        int heals = 0;
        int renders = 0;
        var lines = new List<string>();
        Action<string?>? onChanged = null;
        ConcurrentQueue<ExcelAction> macros = new();

        Mock<IExcelApplicationAdapter> adapter = new();
        _ = adapter
            .Setup(a => a.SubscribeSheetChanged(It.IsAny<Action<string?>>()))
            .Callback<Action<string?>>(handler => onChanged = handler)
            .Returns(Mock.Of<IDisposable>());
        Mock<ISheetChangeAnalyzer> analyzer = new();
        _ = analyzer.Setup(a => a.ShouldAutoRefresh(It.IsAny<string?>())).Returns(true);
        _ = analyzer.Setup(a => a.ResolveChangedChart(It.IsAny<string?>())).Returns(chartA);
        _ = analyzer.Setup(a => a.ChartStillExists(It.IsAny<GanttChartRef>())).Returns(true);
        _ = analyzer.Setup(a => a.IsTypeColumnChange(It.IsAny<string?>())).Returns(true);

        using GanttRefreshScheduler scheduler = new(
            adapter.Object,
            analyzer.Object,
            macros.Enqueue,
            () => { },
            trace: line => lines.Add(line),
            typeHeal: _ => heals++,
            chartRefresh: _ => renders++,
            workbookGeneration: () => generation);
        scheduler.Activate();

        Assert.NotNull(onChanged);
        onChanged!("\"Book|SheetA\"!C5");

        Assert.True(
            SpinWait.SpinUntil(() => macros.Count == 1, TimeSpan.FromSeconds(5)),
            "The burst queued nothing.");

        // The workbook switches after the debounce fired but before the macro runs.
        generation = 2;
        Assert.True(macros.TryDequeue(out ExcelAction? macro));
        macro!();

        Assert.Equal(0, heals);
        Assert.Equal(0, renders);
        Assert.Contains(
            lines,
            line => line.Contains("gantt.refresh drop reason=workbook-changed", StringComparison.Ordinal));
    }

    private static GanttRefreshScheduler CreateScheduler(
        Action<ExcelAction> queue,
        Action refresh,
        Action? stateRefresh = null) =>
        new(
            Mock.Of<IExcelApplicationAdapter>(),
            Mock.Of<ISheetChangeAnalyzer>(),
            queue,
            refresh,
            stateRefresh: stateRefresh);
}
