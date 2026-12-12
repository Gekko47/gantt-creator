using System.Diagnostics;
using System.Globalization;
using GanttCreator.Core;
using GanttCreator.Office;

namespace GanttCreator.AddIn;

/// <summary>
/// Schedules a debounced automatic Gantt refresh when the user edits
/// chart-affecting cells in <c>tblGanttData</c>.
/// </summary>
/// <remarks>
/// <para>
/// Excel's <c>SheetChange</c> event fires on every cell edit. The scheduler
/// consults <see cref="ISheetChangeAnalyzer.ShouldAutoRefresh"/> to decide
/// whether the change warrants an automatic refresh: chart-affecting data
/// and presentation changes do; <c>Duration</c> is engine-driven. Changes are debounced so
/// rapid multi-cell edits produce a single refresh rather than one per edit: the first
/// accepted change of a burst waits 100 ms and the second escalates to 300 ms.
/// </para>
/// <para>
/// The automatic refresh is silent: it writes progress to the status bar and
/// never shows a modal dialog, so it never interrupts the user's workflow.
/// Blocking errors are still reported through the status bar.
/// </para>
/// <para>
/// <b>Timer safety.</b> The Dispose method on System.Threading.Timer does
/// not cancel already-queued callbacks, so rapid edits can cause a stale
/// timer callback to fire after a newer timer has been created. A
/// <see cref="_timerGeneration"/> counter is incremented on every
/// <see cref="ResetTimer"/> and checked in <see cref="OnTimerElapsed"/>;
/// callbacks from a superseded generation exit without queuing a refresh,
/// preventing double rendering.
/// </para>
/// <para>
/// <b>Change tracking.</b> The safe refresh validates and builds the complete
/// table before reconciliation, so events schedule a debounced full refresh.
/// </para>
/// <para>
/// All Excel COM calls run on the Excel main STA thread via
/// <see cref="ExcelDna.Integration.ExcelAsyncUtil"/>. The timer callback
/// itself runs on a thread-pool thread and is marshalled accordingly.
/// </para>
/// </remarks>
internal sealed class GanttRefreshScheduler : IDisposable
{
    /// <summary>The coalescing window for a burst of worksheet cell edits.</summary>
    /// <remarks>
    /// A user pasting, or dragging a fill, raises its events together (the owner's trace shows
    /// nine inside 3.4 ms), so the window is long enough to collapse a burst into one render.
    /// </remarks>
    private const int _cellDebounceMilliseconds = 300;

    /// <summary>The coalescing window for the FIRST accepted cell change of a burst.</summary>
    /// <remarks>
    /// A lone cell edit pays the whole burst window for no coalescing benefit, and the 2026-11-20
    /// trace made that window the largest single term in click-to-plot (300 ms of debounce against
    /// a 10-115 ms macro queue and a 164-1072 ms pipeline). The escalation below is what keeps
    /// paste coalescing: it only has to win the gap between a paste's events, measured at ~0.4 ms,
    /// so 100 ms is ample margin for a slow host delivering an event late.
    /// </remarks>
    private const int _singleCellDebounceMilliseconds = 100;

    /// <summary>The coalescing window for a successful command.</summary>
    /// <remarks>
    /// A command has already finished its own writes before it schedules, so the only
    /// events left to absorb are the ones its write emitted — not a user burst. Waiting
    /// the full cell window added 300ms of dead time between a button click and the
    /// plot, which is exactly the latency the owner reported.
    /// </remarks>
    private const int _commandDebounceMilliseconds = 50;

    /// <summary>The cell-edit coalescing window, exposed for the policy pin.</summary>
    internal static readonly TimeSpan CellDebounce = TimeSpan.FromMilliseconds(_cellDebounceMilliseconds);

    /// <summary>The first-change coalescing window, exposed for the policy pin.</summary>
    internal static readonly TimeSpan SingleCellDebounce =
        TimeSpan.FromMilliseconds(_singleCellDebounceMilliseconds);

    /// <summary>The post-command coalescing window, exposed for the policy pin.</summary>
    internal static readonly TimeSpan CommandDebounce = TimeSpan.FromMilliseconds(_commandDebounceMilliseconds);

    private readonly IExcelApplicationAdapter _adapter;
    private readonly ISheetChangeAnalyzer _analyzer;
    private readonly Action<ExcelDna.Integration.ExcelAction> _queueAsMacro;
    private readonly Action? _refresh;

    /// <summary>
    /// Runs the pass for the chart captured when the change happened, or
    /// <see langword="null"/> when this composition has no chart-aware refresh.
    /// </summary>
    private readonly Action<GanttChartRef>? _chartRefresh;

    /// <summary>One chart's pending burst (CR05a): accepted work survives sheet navigation
    /// within the workbook and coalesces only with work for the same chart.</summary>
    private sealed class PendingBurst
    {
        public GanttChartRef? Chart;
        public string Source = "cell";
        public string Target = string.Empty;
        public int Events;
        public long AnalyzerTicks;
        public bool TouchesType;
        public int BurstLength;

        /// <summary>The workbook generation captured when the burst was created (CR05b).</summary>
        public int? Generation;
    }

    private readonly Lock _pendingGate = new();
    private readonly Dictionary<GanttChartId, PendingBurst> _pendingByChart = [];
    private PendingBurst? _pendingChartless;
    private readonly HashSet<GanttChartId> _commandPendingCharts = [];
    private bool _commandPendingChartless;
    private System.Threading.Timer? _timer;
    private int _timerGeneration;

    /// <summary>Where a burst's <c>gantt.refresh detect</c> line goes, or null to discard it.</summary>
    private readonly Action<string>? _trace;

    /// <summary>
    /// Creates the debounce timer, or <see langword="null"/> for the real host timer.
    /// </summary>
    /// <remarks>
    /// A test seam, and the reason the two window facts are deterministic: they assert the due time
    /// the scheduler ASKED for, so a loaded machine cannot make a 100 ms window look like a 300 ms
    /// one. An earlier version measured wall-clock arrival against a 250 ms deadline and failed in
    /// `verify-quick` while the box was also running the analyzer and script gates.
    /// </remarks>
    private readonly Func<int, Action, System.Threading.Timer>? _timerFactory;

    private IDisposable? _sheetChangeSubscription;

    /// <summary>Set before the timer is stopped, so a callback in flight returns without marshalling.</summary>
    private volatile bool _disposed;

    /// <summary>Set before the timer is disposed, so a callback that has not started yet is a no-op.</summary>
    private volatile bool _timerStopped;

    /// <summary>Timer callbacks that have started but not yet returned; teardown waits for zero.</summary>
    private int _callbacksInFlight;

    // A successful command's queued refresh is tracked per chart (CR05a), so the cell
    // events that command's own writes emit are folded into it instead of restarting the
    // longer cell window, without suppressing a genuine change to another chart.

    /// <summary>
    /// Republishes the ribbon snapshot when a burst's render is suspended, or
    /// <see langword="null"/> when nothing tracks it.
    /// </summary>
    /// <remarks>
    /// The ribbon is a projection of the table, not of the render, so it is never suspended
    /// (owner ruling 2026-11-27). This is the action the debounce runs when the chart must stay
    /// still; the pass republishes through its own postlude when it is allowed to run.
    /// </remarks>
    private readonly Action? _stateRefresh;

    /// <summary>
    /// Heals a Type edit's row before the burst's action, for the burst's captured chart,
    /// or null when nothing tracks it (R5.23, CR05a). It runs even when the render is suspended.
    /// </summary>
    private readonly Action<GanttChartRef?>? _typeHeal;

    /// <summary>Reads the current workbook-activation generation, or null in compositions
    /// without one (CR05b proof points 1-2).</summary>
    private readonly Func<int>? _workbookGeneration;

    internal GanttRefreshScheduler(IExcelApplicationAdapter adapter, ISheetChangeAnalyzer analyzer)
        : this(
            adapter,
            analyzer,
            QueueMacro,

            // No chart-less pass in production (plan §13.3): chartRefresh below always has a
            // chart, and a burst that captured none is dropped rather than rendering chart 1.
            refresh: null,
            preferences: ProtectionPreferences.Shared,
            AutoRefreshPreferences.Shared,
            CommandBoundary.Instance.WriteTechnicalRecord,
            stateRefresh: () => RibbonStateService.Instance.RefreshAfterTableChange(),
            typeHeal: TypeChangeHealCommand.RunForExcel,
            chartRefresh: RefreshSheetCommand.RunSilentForChart,
            workbookGeneration: () => RibbonStateService.Instance.WorkbookGeneration)
    {
    }

    internal GanttRefreshScheduler(
        IExcelApplicationAdapter adapter,
        ISheetChangeAnalyzer analyzer,
        Action<ExcelDna.Integration.ExcelAction> queueAsMacro,
        Action? refresh = null,
        IProtectionPreferenceSource? preferences = null,
        IAutoRefreshPreferenceSource? autoRefresh = null,
        Action<string>? trace = null,
        Func<int, Action, System.Threading.Timer>? timerFactory = null,
        Action? stateRefresh = null,
        Action<GanttChartRef?>? typeHeal = null,
        Action<GanttChartRef>? chartRefresh = null,
        Func<int>? workbookGeneration = null)
    {
        _adapter = adapter ?? throw new ArgumentNullException(nameof(adapter));
        _analyzer = analyzer ?? throw new ArgumentNullException(nameof(analyzer));
        _queueAsMacro = queueAsMacro ?? throw new ArgumentNullException(nameof(queueAsMacro));
        if (refresh is null && chartRefresh is null)
        {
            throw new ArgumentNullException(
                nameof(refresh),
                "A scheduler needs a chart-bound refresh action or a plain one.");
        }

        _refresh = refresh;
        _preferences = preferences;
        _autoRefresh = autoRefresh;
        _trace = trace;
        _timerFactory = timerFactory;
        _stateRefresh = stateRefresh;
        _typeHeal = typeHeal;
        _chartRefresh = chartRefresh;
        _workbookGeneration = workbookGeneration;
    }

    /// <summary>
    /// The CHART toggle, or <see langword="null"/> when nothing tracks it (ADR-0055 clause 7).
    /// </summary>
    /// <remarks>
    /// While the chart is unlocked an automatic refresh would rebuild the chart underneath a manual
    /// drag, so the RENDER stays quiet. The ribbon projection is not a rebuild and is never
    /// suspended. An explicit Refresh is unaffected: that is the user asking for the rebuild.
    /// Unlocking the sheet's CELLS is deliberately not a suspension — a cell edit is the input an
    /// automatic refresh exists to consume, and suppressing it would leave the chart stale for as
    /// long as the user keeps cells unlocked.
    /// </remarks>
    private readonly IProtectionPreferenceSource? _preferences;

    /// <summary>
    /// The user's persisted automatic-refresh switch, or <see langword="null"/> when nothing tracks
    /// it (R5.20). Null means enabled, so every existing test and every caller that does not care
    /// about the switch keeps the behaviour it had.
    /// </summary>
    private readonly IAutoRefreshPreferenceSource? _autoRefresh;

    /// <summary>Gets whether automatic refresh is suspended by an unlocked chart.</summary>
    private bool IsSuspendedByUnlock => _preferences?.ChartLocked == false;

    /// <summary>
    /// Gets whether an automatic render may be scheduled at all.
    /// </summary>
    /// <remarks>
    /// Two independent reasons suspend the render, and they compose: an unlocked chart is a manual
    /// edit in progress, and the persisted switch is the user asking for the explicit Refresh to be
    /// the only rebuild. Neither suspends the ribbon projection, which is a read of the table and a
    /// UI invalidation. An explicit Refresh is never affected by this predicate — it does not come
    /// through this class.
    /// </remarks>
    private bool IsSuspended => IsSuspendedByUnlock || _autoRefresh?.AutoRefreshEnabled == false;

    /// <summary>
    /// Returns the switch this scheduler reads, for test verification only.
    /// </summary>
    /// <remarks>
    /// The production constructor must hand the process-wide
    /// <see cref="AutoRefreshPreferences.Shared"/> to the pipeline, or the ribbon's toggle writes
    /// a value nothing consults and every test still passes. That wiring fact is asserted through
    /// this accessor rather than by scheduling a real pass into Excel.
    /// </remarks>
    internal IAutoRefreshPreferenceSource? GetAutoRefreshSource() => _autoRefresh;

    private static void QueueMacro(ExcelDna.Integration.ExcelAction macro) =>
        ExcelDna.Integration.ExcelAsyncUtil.QueueAsMacro(macro);

    /// <summary>
    /// Activates the scheduler: subscribes to worksheet cell changes.
    /// Safe to call multiple times; each call replaces the previous
    /// subscription.
    /// </summary>
    public void Activate()
    {
        if (_disposed)
        {
            return;
        }

        Deactivate();

        _sheetChangeSubscription = _adapter.SubscribeSheetChanged(OnSheetChanged);
    }

    /// <summary>
    /// Deactivates the scheduler: detaches the sheet-change subscription and
    /// disposes any pending timer.
    /// </summary>
    public void Deactivate()
    {
        _ = Interlocked.Increment(ref _timerGeneration);
        DisposeTimer();
        _sheetChangeSubscription?.Dispose();
        _sheetChangeSubscription = null;
    }

    /// <summary>
    /// Schedules the coalesced pass a successful command asked for.
    /// </summary>
    /// <param name="chart">
    /// The chart the command acted on, or <see langword="null"/> to resolve the active chart.
    /// </param>
    /// <remarks>
    /// <para>
    /// <b>The command's pass names its chart.</b> A command has no changed address to resolve, so
    /// this path used to write <see langword="null"/> and the timer ran the historical first-match
    /// pass: every automatic refresh rebuilt the workbook's FIRST chart, whichever chart the user
    /// was on (owner report 2026-11-30, live log 09:28 — automatic passes wrote the 95-shape first
    /// chart while the manual Refresh on the same sheet wrote the secondary chart's 88 shapes).
    /// A null argument still resolves the chart the active sheet carries, so a caller that cannot
    /// name one is not silently re-targeted at the first chart.
    /// </para>
    /// <para>
    /// The command's own cell writes raise SheetChange synchronously; without the flag below they
    /// would reset the timer to the longer cell window and delay (or duplicate) the pass the command
    /// just asked for. Cleared when the queued macro runs, so a genuine edit made while the refresh
    /// is in flight still schedules the follow-up pass.
    /// </para>
    /// </remarks>
    internal void ScheduleCommandRefresh(GanttChartRef? chart = null)
    {
        if (_disposed || IsSuspended)
        {
            return;
        }

        GanttChartRef? resolved = chart ?? ResolveActiveChart();
        lock (_pendingGate)
        {
            if (resolved is not null)
            {
                _ = _commandPendingCharts.Add(resolved.Id);
            }
            else
            {
                _commandPendingChartless = true;
            }

            PendingBurst burst = GetOrCreateBurstLocked(resolved);
            burst.Chart = resolved;
            burst.Source = "command";
        }

        ResetTimer(_commandDebounceMilliseconds);
    }

    /// <summary>Returns the pending burst for a chart (or the chartless slot), creating it.
    /// Caller holds <see cref="_pendingGate"/>.</summary>
    private PendingBurst GetOrCreateBurstLocked(GanttChartRef? chart)
    {
        if (chart is null)
        {
            _pendingChartless ??= NewBurst();
            return _pendingChartless;
        }

        if (!_pendingByChart.TryGetValue(chart.Id, out PendingBurst? burst))
        {
            burst = NewBurst();
            _pendingByChart[chart.Id] = burst;
        }

        return burst;
    }

    private PendingBurst NewBurst() => new() { Generation = _workbookGeneration?.Invoke() };

    /// <summary>
    /// Asks the analyzer which chart the active sheet carries, or <see langword="null"/>.
    /// </summary>
    /// <returns>The active chart, or <see langword="null"/> when there is none or the probe fails.</returns>
    /// <remarks>
    /// Only reached when the caller supplied no chart, so a command that already resolved one pays
    /// no additional host sweep. A null result keeps the first-match pass a one-chart workbook has
    /// always used; it is never a reason to refuse the command's own refresh.
    /// </remarks>
    private GanttChartRef? ResolveActiveChart()
    {
#pragma warning disable CA1031 // A probe failure degrades to the first-match pass; it never throws.
        try
        {
            return _analyzer.ResolveActiveChart();
        }
        catch (Exception)
        {
            return null;
        }
#pragma warning restore CA1031
    }

    internal void CancelPendingRefresh()
    {
        _ = Interlocked.Increment(ref _timerGeneration);
        lock (_pendingGate)
        {
            _pendingByChart.Clear();
            _pendingChartless = null;
            _commandPendingCharts.Clear();
            _commandPendingChartless = false;
        }

        DisposeTimer();
    }

    /// <summary>
    /// Handles a worksheet cell change: if the changed address warrants an
    /// automatic refresh and resets the debounce timer.
    /// </summary>
    /// <param name="changedAddress">The Excel-style address of the changed range.</param>
    private void OnSheetChanged(string? changedAddress)
    {
        // A command's own writes are folded into its pending pass for THAT chart only
        // (CR05a): a genuine change to another chart is never suppressed by it.
        GanttChartRef? changedChart = null;
        bool resolved = false;
        bool anyCommandPending;
        lock (_pendingGate)
        {
            anyCommandPending = _commandPendingCharts.Count > 0 || _commandPendingChartless;
        }

        if (anyCommandPending)
        {
            changedChart = _analyzer.ResolveChangedChart(changedAddress);
            resolved = true;
            lock (_pendingGate)
            {
                bool suppress = changedChart is not null
                    ? _commandPendingCharts.Contains(changedChart.Id)
                    : _commandPendingChartless;
                if (suppress)
                {
                    return;
                }
            }
        }

        // The render suspension is NOT consulted here. The ribbon snapshot is a projection of
        // the table and is never suspended, so an accepted change still has to reach it while
        // the chart stays put. Which action the burst runs is chosen when the debounce fires,
        // because the switch or the lock can change inside the window.

        // The analyzer cost is paid per changed cell, before the debounce, so it is invisible in the
        // pipeline's own timings. Accumulate it for the burst and report it with the pass.
        long analyzerStarted = Stopwatch.GetTimestamp();
        bool chartAffecting = _analyzer.ShouldAutoRefresh(changedAddress);
        long analyzerTicks = Stopwatch.GetTimestamp() - analyzerStarted;
        if (!chartAffecting)
        {
            return;
        }

        // Capture the owning chart NOW, while the address still names the edited sheet: the pass
        // runs after the debounce, by which time the user may have switched sheets.
        if (!resolved)
        {
            changedChart = _analyzer.ResolveChangedChart(changedAddress);
        }

        bool touchesType = _analyzer.IsTypeColumnChange(changedAddress);
        string target = TargetOf(changedAddress);
        int window;
        lock (_pendingGate)
        {
            PendingBurst burst = GetOrCreateBurstLocked(changedChart);
            burst.Chart = changedChart;
            burst.Source = "cell";
            burst.Events++;
            burst.AnalyzerTicks += analyzerTicks;
            if (touchesType)
            {
                burst.TouchesType = true;
            }

            if (target.Length > 0)
            {
                burst.Target = target;
            }

            burst.BurstLength++;

            // The first accepted change of a burst gets the short window; a second change proves the
            // burst is a paste or a fill and takes the long one.
            window = burst.BurstLength == 1
                ? _singleCellDebounceMilliseconds
                : _cellDebounceMilliseconds;
        }

        ResetTimer(window);
    }

    /// <summary>
    /// Returns the <c>book|sheet</c> part of a changed address, or an empty string when the address
    /// carries none.
    /// </summary>
    /// <param name="changedAddress">The address the sheet-change event reported.</param>
    /// <returns>The owner prefix, trimmed of the quoting Excel adds, or an empty string.</returns>
    internal static string TargetOf(string? changedAddress)
    {
        if (string.IsNullOrEmpty(changedAddress))
        {
            return string.Empty;
        }

        int bang = changedAddress.LastIndexOf('!');
        return bang <= 0 ? string.Empty : changedAddress[..bang].Trim('"', '\'');
    }

    /// <summary>
    /// Records the debounce segment of one pass: how many cell changes were analysed, what they
    /// cost, how long the macro wait was, and which workbook/sheet the schedule targeted.
    /// </summary>
    /// <param name="source">Whether a cell edit or a command scheduled the pass.</param>
    /// <param name="events">Accepted cell changes in the burst.</param>
    /// <param name="detectMilliseconds">Analyzer time the burst paid before the debounce.</param>
    /// <param name="queuedMilliseconds">Timer fire to macro entry.</param>
    /// <param name="target">The <c>book|sheet</c> captured at schedule time, or an empty string.</param>
    private void TraceDetect(
        string source,
        int events,
        double detectMilliseconds,
        double queuedMilliseconds,
        string target) =>
        _trace?.Invoke(string.Create(
            CultureInfo.InvariantCulture,
            $"gantt.refresh detect source={source} events={events} detectms={detectMilliseconds:0.#} queuedms={queuedMilliseconds:0.#} scheduled=\"{target}\""));

    /// <summary>
    /// Resets (or starts) the debounce timer. Each change restarts the window, so rapid
    /// multi-cell edits coalesce into one refresh; the window is the caller's, because a
    /// burst's later changes wait longer than its first.
    /// The generation counter is incremented so stale timer callbacks from
    /// superseded timers can be detected and discarded.
    /// </summary>
    /// <param name="debounceMilliseconds">The window this change waits for.</param>
    private void ResetTimer(int debounceMilliseconds)
    {
        DisposeTimer();
        int generation = Interlocked.Increment(ref _timerGeneration);

        // Armed again: a callback too old for the new generation is still discarded by the check above.
        _timerStopped = false;
        if (_timerFactory is not null)
        {
            _timer = _timerFactory(debounceMilliseconds, () => OnTimerElapsed(generation));
            return;
        }

        // A local function keeps the callback shape unambiguous, so the two
        // parenthesis style rules never disagree about this expression.
        void HandleDebounceElapsed(object? state)
        {
            _ = state;
            OnTimerElapsed(generation);
        }

        _timer = new System.Threading.Timer(
            HandleDebounceElapsed,
            null,
            debounceMilliseconds,
            Timeout.Infinite);
    }

    /// <summary>
    /// Timer elapsed: runs the silent refresh on the Excel main thread.
    /// Callbacks from a superseded timer generation are discarded to prevent
    /// double rendering when <see cref="ResetTimer"/> is called before the
    /// previous timer's callback has fired.
    /// </summary>
    /// <param name="generation">The timer generation that created this callback.</param>
    private void OnTimerElapsed(int generation)
    {
        // Counted so teardown can wait for a callback that has already started; the finally block
        // decrements it even when the body returns early, which is the common case.
        _ = Interlocked.Increment(ref _callbacksInFlight);
        try
        {
            RunTimerElapsed(generation);
        }
        finally
        {
            _ = Interlocked.Decrement(ref _callbacksInFlight);
        }
    }

    /// <summary>Runs one debounce callback body. Callers must have counted it in flight.</summary>
    /// <param name="generation">The timer generation that created this callback.</param>
    private void RunTimerElapsed(int generation)
    {
        // Discard stale callbacks from superseded timer generations, and callbacks that started before
        // teardown set the stop flag. Both checks precede every marshal and every host call.
        if (generation != _timerGeneration || _timerStopped)
        {
            return;
        }

        // Snapshot every chart's pending burst (CR05a) and clear the slots, so an edit made
        // while the macro is queued starts a fresh burst rather than joining this one.
        List<PendingBurst> bursts;
        lock (_pendingGate)
        {
            bursts = [.. _pendingByChart.Values];
            if (_pendingChartless is not null)
            {
                bursts.Add(_pendingChartless);
            }

            _pendingByChart.Clear();
            _pendingChartless = null;
            _commandPendingCharts.Clear();
            _commandPendingChartless = false;
        }

        if (bursts.Count == 0)
        {
            return;
        }

        // Re-check at the last moment: the chart can be unlocked, or the switch turned off,
        // between the debounce and this callback. That suspends the RENDER only. The ribbon is a
        // projection of the table and is never suspended, so the burst still reaches it.
        bool suspended = IsSuspended;
        if (suspended && _stateRefresh is null && bursts.All(burst => !burst.TouchesType))
        {
            // Nothing tracks the projection in this composition (a harness, or a host that never
            // wired the state service), so a suspended burst keeps the old no-op behaviour. A
            // Type burst is not a projection, though: its heal below is still owed, and tying it
            // to the projection's presence would silently drop it.
            return;
        }

        long firedTicks = Stopwatch.GetTimestamp();

        // A callback can pass the generation check above and still be here when teardown starts.
        // DisposeTimer waits for such a callback, so this is belt and braces: never marshal into an
        // add-in that has already been torn down.
        if (_disposed)
        {
            return;
        }

        // Marshal to the Excel main STA thread before touching COM.
        _queueAsMacro(() =>
        {
            if (!_disposed && generation == Volatile.Read(ref _timerGeneration))
            {
                foreach (PendingBurst burst in bursts)
                {
                    RunBurst(burst, suspended, firedTicks);
                }
            }
        });
    }

    /// <summary>Runs one chart's burst on the Excel main STA thread (CR05a).</summary>
    private void RunBurst(PendingBurst burst, bool suspended, long firedTicks)
    {
        // A command path never consults the analyzer, so it reports zero (observed
        // 2026-11-20: `source=command detectms=0.4` misattributed analyzer cost).
        double analyzerMilliseconds = string.Equals(burst.Source, "command", StringComparison.Ordinal)
            ? 0d
            : burst.AnalyzerTicks * 1000d / Stopwatch.Frequency;

        // The detect line names the action this burst produced: "state" when the render was
        // suspended, the original source otherwise. Emitted before the pipeline's own lines.
        TraceDetect(
            suspended ? "state" : burst.Source,
            burst.Events,
            analyzerMilliseconds,
            Stopwatch.GetElapsedTime(firedTicks).TotalMilliseconds,
            burst.Target);

        // CR05b proof points (1)-(2): a workbook switch since the burst was accepted drops
        // it whole — no Type heal, no render, no retargeting to the now-active workbook.
        if (burst.Generation is { } capturedGeneration
            && _workbookGeneration is not null
            && capturedGeneration != _workbookGeneration())
        {
            _trace?.Invoke(string.Create(
                CultureInfo.InvariantCulture,
                $"gantt.refresh drop reason=workbook-changed scheduled=\"{burst.Target}\""));
            return;
        }

        // The debounce window is long enough for the edited sheet to be deleted. The captured
        // chart is checked HERE, on the Excel main thread, before Type heal as well as before
        // render (CR05a): acting on a chart that no longer exists would refuse for a chart the
        // user removed, or be re-targeted at whichever chart now answers the same sheet name.
        bool mustExist = burst.Chart is not null && (_chartRefresh is not null || burst.TouchesType);
        if (mustExist && !_analyzer.ChartStillExists(burst.Chart!))
        {
            _trace?.Invoke(string.Create(
                CultureInfo.InvariantCulture,
                $"gantt.refresh drop reason=chart-deleted scheduled=\"{burst.Target}\""));
            return;
        }

        if (burst.TouchesType)
        {
            _typeHeal?.Invoke(burst.Chart);
        }

        if (suspended)
        {
            _stateRefresh?.Invoke();
            return;
        }

        if (_chartRefresh is not null)
        {
            // A workbook-level burst captured no chart. Rendering is chart work, and the
            // workbook's first chart is not the sheet the user is looking at (ADR-0078 D4),
            // so the burst is dropped rather than repainting chart 1 — including its
            // protection, which the release window would have re-applied to that sheet
            // (owner report 2026-11-30, plan §13.3).
            if (burst.Chart is null)
            {
                _trace?.Invoke(string.Create(
                    CultureInfo.InvariantCulture,
                    $"gantt.refresh drop reason=no-chart scheduled=\"{burst.Target}\""));
                return;
            }

            _chartRefresh(burst.Chart);
        }
        else
        {
            _refresh?.Invoke();
        }
    }

    /// <summary>
    /// Disposes the debounce timer and waits until a callback that has already started has finished.
    /// </summary>
    /// <remarks>
    /// <b>Why a stop flag and a deadline, not just <c>Dispose()</c>.</b> A timer queues its callback for
    /// a thread-pool thread, so a callback can still run after <c>Dispose()</c> returns — the platform
    /// documents exactly that. The callback's last act is to marshal into Excel, so a survivor reaches
    /// <c>ExcelAsyncUtil</c> after the add-in is gone and faults on a thread-pool thread that no caller
    /// can observe or handle (observed as a crashed test host, 2026-11-30).
    /// <para>
    /// Two windows have to be closed, and neither needs a host call. A callback that has <b>not started</b>
    /// reads <see cref="_timerStopped"/> before moving on, so setting the flag first makes it a no-op. A
    /// callback that <b>has started</b> is counted by <see cref="_callbacksInFlight"/>; the deadline wait
    /// below is how teardown knows it has finished. The poll is the repository's mandated form of waiting
    /// (a named condition with a deadline), and the flag is ordered before it, so a callback that starts
    /// during the poll still cannot marshal.
    /// </para>
    /// </remarks>
    private void DisposeTimer()
    {
        _timerStopped = true;
        _timer?.Dispose();
        _timer = null;

        if (!SpinWait.SpinUntil(
                () => Volatile.Read(ref _callbacksInFlight) == 0,
                TimeSpan.FromSeconds(5)))
        {
            _trace?.Invoke("gantt.refresh timer did not drain within 5s");
        }
    }

    /// <inheritdoc />
    public void Dispose()
    {
        if (_disposed)
        {
            return;
        }

        _disposed = true;
        Deactivate();
    }
}
