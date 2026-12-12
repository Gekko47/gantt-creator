using ExcelDna.Integration.CustomUI;
using GanttCreator.Core;
using GanttCreator.Core.Scene;
using GanttCreator.Office;

namespace GanttCreator.AddIn;

/// <summary>
/// The Ribbon state service: the single owner of the dynamic Ribbon getters'
/// input and of the invalidate mechanism.
/// </summary>
/// <remarks>
/// <para>
/// docs/02-ARCHITECTURE.md "Ribbon and commands": every callback is a thin error
/// boundary and dynamic Ribbon state getters must be fast and side-effect-free.
/// <see cref="GetEnabled"/> therefore reads one cached <see cref="RibbonState"/>
/// â€” it never probes Excel, never touches the ribbon handle, and never writes a
/// log record. The snapshot changes only inside <see cref="Refresh"/>, which is
/// driven by <c>onLoad</c>, by workbook-state events from the Office adapter,
/// and by each command the ribbon runs.
/// </para>
/// <para>
/// The invalidate mechanism is the handle Excel passes to the RibbonX
/// <c>onLoad</c> callback: Excel-DNA's own guidance is to keep that object and
/// call <c>Invalidate</c>/<c>InvalidateControl</c> later to drive dynamic
/// <c>getEnabled</c>/<c>getVisible</c> updates. The service is a singleton per
/// Excel session (<see cref="Instance"/>, <see cref="Reset"/>), mirroring the
/// <see cref="DiagnosticsService"/> and <see cref="CommandBoundary"/> pattern;
/// the ribbon handle and the application adapter are injected by
/// <see cref="GanttRibbon.OnLoad(IRibbonUI)"/> and <see cref="AddInHost"/> and are not
/// owned by the service.
/// </para>
/// <para>
/// CA1031: this type is reached from Ribbon callbacks and from Excel
/// application events, where a propagating exception surfaces as a host error
/// dialog. Every failure path is individually guarded and degrades to a safe
/// direction: the previous snapshot, a fail-open getter value, or no
/// invalidation.
/// </para>
/// </remarks>
internal partial class RibbonStateService
{
    private static RibbonStateService? _instance;
    private static readonly Lock _instanceGate = new();

    private IRibbonUI? _ribbon;
    private IExcelApplicationAdapter? _applicationAdapter;

    /// <summary>
    /// The command boundary the setting writers report a failed persist through.
    /// Defaults to the session singleton; injectable so a headless test can
    /// install a capturing presenter instead of the modal dialog the production
    /// boundary shows.
    /// </summary>
    private CommandBoundary _commandBoundary = CommandBoundary.Instance;
    private Func<bool?>? _logAvailabilitySource;

    /// <summary>
    /// This session's Excel event connections and coalescing refresh scheduler, or null before
    /// <see cref="Activate"/> creates it. The handlers stay on this service because they
    /// transition state it owns; the lifetime (attach, replace, detach once) is
    /// <see cref="RibbonEventWiring"/>.
    /// </summary>
    private RibbonEventWiring? _eventWiring;

    /// <summary>The standalone selection identifier (R5.5 ruling 6), or null when not wired.</summary>
    private ISelectionIdentifier? _selectionIdentifier;

    private IConfigCatalogueWriter? _catalogueWriter;
    private IConfigCatalogueReader? _catalogueReader;
    private IGanttTableReader? _tableReader;
    private IGanttChartLocator? _chartLocator;
    private IPanelGridMeasurementPort? _panelGridMeasurementPort;
    private IColumnVisibilityPort? _columnVisibilityPort;

    /// <summary>
    /// The open-time protection reconcile (R5.26 D5), or null until the host injects the live one.
    /// </summary>
    /// <remarks>
    /// Injected rather than a static call over <c>ExcelDnaUtil.Application</c>: the AddIn tests must
    /// be able to raise workbook events without releasing or re-protecting the developer's live
    /// workbook. The live composition supplies <see cref="WorksheetProtectionReconciler"/>; a test
    /// supplies an inert fake.
    /// </remarks>
    private IWorksheetProtectionReconciler? _protectionReconciler;

    /// <summary>
    /// The columns the user has hidden through the column dropdown (R5.18h). Seeded
    /// from the live worksheet so the items state the real state, and replaced
    /// whenever the dropdown changes it.
    /// </summary>
    private HashSet<string> _hiddenColumns = new(StringComparer.Ordinal);

    /// <summary>Accepted render facts for one chart (CR01, ARCHITECTURE §1.3): keyed by chart
    /// identity within the current workbook generation, never shared across charts.</summary>
    private sealed class AcceptedChartFacts
    {
        public bool RenderCurrent;
        public IReadOnlySet<string>? SceneIds;
        public IReadOnlyList<SceneWarning> Warnings = [];
        public IReadOnlyList<GanttValidationIssue> ValidationIssues = [];
        public DateTimeOffset? LastRenderAtUtc;
    }

    private readonly Dictionary<GanttChartId, AcceptedChartFacts> _acceptedByChart = [];
    private AcceptedChartFacts? _unkeyedAcceptedFacts;
    private int _workbookGeneration;

    /// <summary>
    /// The workbook-activation generation (CR01/CR04/CR05b, ARCHITECTURE §1.3): incremented on
    /// every workbook activation, workbook-state change and teardown; never persisted and never
    /// decremented. Deferred work captures it at origin time and must prove it unchanged at
    /// publication time.
    /// </summary>
    internal int WorkbookGeneration => Volatile.Read(ref _workbookGeneration);

    /// <summary>Advances the workbook-activation generation, invalidating every deferred
    /// capture taken under the previous generation.</summary>
    internal void AdvanceWorkbookGeneration() =>
        _ = Interlocked.Increment(ref _workbookGeneration);

    /// <summary>Returns the accepted facts for a chart (the unkeyed slot when no chart identity
    /// is available, as in locator-less test compositions), optionally creating them.</summary>
    private AcceptedChartFacts? FactsFor(GanttChartRef? chart, bool create)
    {
        if (chart is null)
        {
            if (create)
            {
                _unkeyedAcceptedFacts ??= new AcceptedChartFacts();
            }

            return _unkeyedAcceptedFacts;
        }

        if (!_acceptedByChart.TryGetValue(chart.Id, out AcceptedChartFacts? facts) && create)
        {
            facts = new AcceptedChartFacts();
            _acceptedByChart[chart.Id] = facts;
        }

        return facts;
    }

    private AcceptedChartFacts? ActiveFacts(bool create) => FactsFor(ActiveChart(), create);

    /// <summary>Drops every chart's accepted facts (workbook boundary, CR01).</summary>
    internal void ClearAcceptedFacts()
    {
        _acceptedByChart.Clear();
        _unkeyedAcceptedFacts = null;
    }

    /// <summary>
    /// Gets a value indicating whether a refresh has completed for the ACTIVE chart since the
    /// workbook state last changed (R8.8, CR01). The Export PNG command consumes it to decide
    /// whether the chart it would export matches the sheet: false after a workbook switch or
    /// before the first completed render of that chart, true after one.
    /// </summary>
    internal bool ChartRenderCurrent => ActiveFacts(create: false)?.RenderCurrent ?? false;

    /// <summary>
    /// Whether the next successful settings read should re-seed the persisted session switches
    /// (R5.20).
    /// </summary>
    /// <remarks>
    /// True until the first read, and set again on a workbook change, because those are the two
    /// moments the workbook's own value is authoritative. The settings read also runs on every
    /// Refresh, and re-seeding there would undo a switch the user had just pressed whose persist
    /// Excel had refused — the ribbon would silently disagree with the click until the file was
    /// reopened.
    /// </remarks>
    private bool _seedPersistedSwitches = true;

    /// <summary>
    /// The parsed <c>ProtectGanttSheet</c> marker for the chart the last settings read described,
    /// or <see langword="null"/> when that read refused (R5.26 D4).
    /// </summary>
    /// <remarks>
    /// Cached from the one configuration read <see cref="LoadPlotSettingsFromWorkbook"/> already
    /// performs, so the reconcile spends no second read. A refused read leaves it null, and the
    /// reconcile then does nothing: an unreadable configuration is never evidence that the sheet
    /// should be adopted.
    /// </remarks>
    private bool? _activeChartProtectsGanttSheet;
    private RibbonState _state = RibbonState.Initial;

    /// <summary>
    /// Replaces the command boundary the setting writers report through. A test
    /// passes a boundary with a capturing presenter, because the production
    /// boundary shows a modal dialog and a headless run of a failing persist
    /// would block forever waiting for it to be dismissed.
    /// </summary>
    /// <param name="boundary">The boundary to use; the session singleton when null.</param>
    internal void SetCommandBoundary(CommandBoundary? boundary) =>
        _commandBoundary = boundary ?? CommandBoundary.Instance;

    /// <summary>Stores warnings only after a complete successful render, for the active chart.</summary>
    internal void UpdateWarnings(IReadOnlyList<SceneWarning> warnings) =>
        UpdateWarnings(warnings, ActiveChart());

    /// <summary>Stores warnings only after a complete successful render, for the pass's chart (CR01).</summary>
    internal void UpdateWarnings(IReadOnlyList<SceneWarning> warnings, GanttChartRef? chart)
    {
        ArgumentNullException.ThrowIfNull(warnings);
        AcceptedChartFacts facts = FactsFor(chart, create: true)!;
        facts.Warnings = [.. warnings];
        facts.LastRenderAtUtc = DateTimeOffset.UtcNow;
    }

    /// <summary>Gets warnings from the active chart's most recent successful render.</summary>
    internal IReadOnlyList<SceneWarning> GetLastSuccessfulSceneWarnings() =>
        ActiveFacts(create: false)?.Warnings ?? [];

    internal DateTimeOffset? GetLastSuccessfulRenderAtUtc() =>
        ActiveFacts(create: false)?.LastRenderAtUtc;

    /// <summary>
    /// Refreshes the displayed automatic plot dates from a completed pass (R5.1a).
    /// </summary>
    /// <param name="plotStart">The inclusive plot start the pass rendered, or null when unknown.</param>
    /// <param name="plotFinish">The inclusive plot finish the pass rendered, or null when unknown.</param>
    /// <remarks>
    /// Only an end in AUTO mode is written: an explicit end's display is the date
    /// the user chose, and a pass must never rewrite it. An end whose formatted
    /// text did not change is not invalidated, so an unrelated automatic pass costs
    /// two comparisons and zero ribbon round-trips. Never throws and never
    /// schedules a pass: it is the tail of one.
    /// </remarks>
    internal void UpdateEffectivePlotDates(DateOnly? plotStart, DateOnly? plotFinish)
    {
        bool startChanged = false;
        bool finishChanged = false;
        RibbonState next = _state;

        if (_state.PlotStartAuto && plotStart is DateOnly start)
        {
            string text = GanttDateFormatting.FormatDdMMMyy(start);
            if (!string.Equals(text, _state.EffectivePlotStartDate, StringComparison.Ordinal))
            {
                next = next with { EffectivePlotStartDate = text };
                startChanged = true;
            }
        }

        if (_state.PlotFinishAuto && plotFinish is DateOnly finish)
        {
            string text = GanttDateFormatting.FormatDdMMMyy(finish);
            if (!string.Equals(text, _state.EffectivePlotFinishDate, StringComparison.Ordinal))
            {
                next = next with { EffectivePlotFinishDate = text };
                finishChanged = true;
            }
        }

        if (!startChanged && !finishChanged)
        {
            return;
        }

        _state = next;
        if (startChanged)
        {
            InvalidateControl(RibbonControlIds.PlotStartDate);
        }

        if (finishChanged)
        {
            InvalidateControl(RibbonControlIds.PlotFinishDate);
        }
    }

    internal void UpdateCurrentValidationIssues(IReadOnlyList<GanttValidationIssue> issues) =>
        UpdateCurrentValidationIssues(issues, ActiveChart());

    /// <summary>Publishes validation issues for the pass's chart (CR01), never the active chart's.</summary>
    internal void UpdateCurrentValidationIssues(IReadOnlyList<GanttValidationIssue> issues, GanttChartRef? chart)
    {
        ArgumentNullException.ThrowIfNull(issues);
        FactsFor(chart, create: true)!.ValidationIssues = [.. issues];
    }

    internal IReadOnlyList<GanttValidationIssue> GetCurrentValidationIssues() =>
        ActiveFacts(create: false)?.ValidationIssues ?? [];

    /// <summary>Opens the read-only list for the active chart's last successful rendered scene.</summary>
    internal void ShowWarningsPanel()
    {
        using WarningsPanelForm dialog = new(
            GetLastSuccessfulSceneWarnings(), GetLastSuccessfulRenderAtUtc(), GetCurrentValidationIssues());
        _ = ShowWarningsPanelDialog(dialog);
    }

    protected virtual DialogResult ShowWarningsPanelDialog(WarningsPanelForm dialog) => dialog.ShowDialog();

    /// <summary>
    /// The metric token naming the frame's outer right padding, in points.
    /// Named once here rather than inlined so the display's chrome split and
    /// the Refresh pipeline's cannot drift (R4.8A D5: a literal here is a
    /// second authority).
    /// </summary>
    private const string _outerPaddingToken = "ChartOuterPaddingPt";

    internal RibbonStateService()
    {
        _addMenu = new EntityAddMenuModel(GetEnabled);
    }

    /// <summary>
    /// The presenter for a user-facing failure. It is a seam rather than a
    /// direct call to <see cref="CommandErrorDialog.Show"/> because that
    /// dialog is modal: a test that drives a refused write would block on a
    /// message box with nobody to dismiss it, so the test could never reach
    /// its own assertion. Every other command in this assembly takes the same
    /// seam (see <see cref="RefreshSheetCommand.RunSilentForChart"/>).
    /// </summary>
    private Action<string> _errorPresenter = CommandErrorDialog.Show;

    /// <summary>
    /// The presenter for a NON-BLOCKING advisory warning.
    /// </summary>
    /// <remarks>
    /// <para>
    /// This is a SEPARATE seam from <see cref="_errorPresenter"/> because the
    /// two have different blocking behaviour, and the difference matters.
    /// </para>
    /// <para>
    /// <b>Why a warning cannot use the modal error dialog.</b> The warnings
    /// here are raised from a ribbon <c>editBox</c> callback -- the user has
    /// typed a date and pressed Enter. A modal dialog there takes the Excel
    /// UI thread hostage until it is dismissed, which also means a headless
    /// test that drives the same path blocks forever: the test could never
    /// reach its own assertion. The error dialog is modal by design (ADR-0006)
    /// and is right for a command that has FAILED, but a rejected keystroke
    /// is not a failed command -- it is a keystroke the ribbon declines.
    /// </para>
    /// <para>
    /// The warning is therefore presented NON-MODALLY: the ribbon's own
    /// status bar, which is where Excel itself reports a rejected edit, and
    /// which needs no dismissal. The default presenter writes to it.
    /// </para>
    /// </remarks>
    private Action<string> _warningPresenter = RibbonStatusBar.Warn;

    /// <summary>
    /// Injects the presenter used for a user-facing failure.
    /// </summary>
    /// <param name="presenter">The presenter; a null presenter restores the default dialog.</param>
    internal void SetErrorPresenter(Action<string>? presenter) =>
        _errorPresenter = presenter ?? CommandErrorDialog.Show;

    /// <summary>
    /// Injects the presenter used for a non-blocking advisory warning.
    /// </summary>
    /// <param name="presenter">The presenter; a null presenter restores the status bar.</param>
    internal void SetWarningPresenter(Action<string>? presenter) =>
        _warningPresenter = presenter ?? RibbonStatusBar.Warn;

    /// <summary>
    /// Injects the catalogue writer that persists plot-range settings to the
    /// workbook configuration sheet. A null writer leaves the persist step
    /// as a no-op, so the in-memory state is still correct and the next
    /// refresh re-reads the worksheet.
    /// </summary>
    /// <param name="writer">The catalogue writer, or null when unavailable.</param>
    internal void SetCatalogueWriter(IConfigCatalogueWriter? writer) => _catalogueWriter = writer;

    /// <summary>
    /// Injects the standalone selection identifier (R5.5 ruling 6) that feeds
    /// the description-label dropdown's per-row gating and item list. A null
    /// identifier leaves the description-label context unavailable, so the dropdown stays
    /// disabled until one is wired. Subsequent calls replace any previous
    /// subscription via <see cref="Activate"/>.
    /// </summary>
    /// <param name="identifier">The selection identifier, or null when unavailable.</param>
    internal void SetSelectionIdentifier(ISelectionIdentifier? identifier) =>
        _selectionIdentifier = identifier;

    /// <summary>
    /// The rows the last successful table read returned (R5.9b). The selection
    /// change handler re-evaluates the structural gates against this snapshot
    /// instead of re-reading the sheet on every cursor move; a failed read
    /// leaves the previous rows in place.
    /// </summary>
    private IReadOnlyList<GanttRowDto> _lastTableRows = [];

    /// <summary>
    /// Returns the injected catalogue writer, or <see langword="null"/> when
    /// the service was not armed. The Initialise-sheet command injects this
    /// instance into the workbook initialiser so the host-rejection evidence
    /// log (wired by <see cref="AddInHost"/>) reaches the writer the command
    /// actually runs â€” the initialiser's default writer has no log, so
    /// without this injection the <c>CatalogueWriteRejected</c> record never
    /// fires.
    /// </summary>
    internal IConfigCatalogueWriter? GetCatalogueWriter() => _catalogueWriter;

    /// <summary>
    /// Injects the catalogue reader that reads plot-range settings from the
    /// workbook configuration sheet. A null reader leaves the read step
    /// as a no-op, so the in-memory state is still correct.
    /// </summary>
    /// <param name="reader">The catalogue reader, or null when unavailable.</param>
    internal void SetCatalogueReader(IConfigCatalogueReader? reader) => _catalogueReader = reader;

    /// <summary>
    /// Injects the open-time protection reconcile (R5.26 D5). A null reconciler leaves activation
    /// and chart entry as pure snapshot refreshes, which is the test default.
    /// </summary>
    /// <param name="reconciler">The reconciler, or null when unavailable.</param>
    internal void SetProtectionReconciler(IWorksheetProtectionReconciler? reconciler) =>
        _protectionReconciler = reconciler;

    /// <summary>
    /// Injects the panel-grid measurement port that supplies the live text-panel
    /// width the plot-width display reads (R5.2). A null port leaves the width
    /// and height displays showing nothing rather than a guess, because there
    /// is no page to measure against.
    /// </summary>
    /// <param name="port">The measurement port, or null when unavailable.</param>
    internal void SetPanelGridMeasurementPort(IPanelGridMeasurementPort? port) => _panelGridMeasurementPort = port;

    /// <summary>
    /// Replaces the column-visibility port (R5.18h), or null when unavailable.
    /// </summary>
    /// <param name="port">The port that reads and applies a table column's visibility.</param>
    /// <remarks>
    /// Seeds the dropdown's state from the live table as soon as the port arrives, so a
    /// ribbon loaded against an already-initialised workbook states the truth before any
    /// sheet is activated. The read is best-effort — a refusal leaves the empty set, which
    /// shows every column as visible until the next activation re-seeds it.
    /// </remarks>
    internal void SetColumnVisibilityPort(IColumnVisibilityPort? port)
    {
        _columnVisibilityPort = port;
        LoadColumnVisibilityFromWorksheet();
    }

    /// <summary>
    /// Injects the table reader that derives the effective AUTO plot dates
    /// from the sheet's event data (fix plan ruling 1). A null reader leaves
    /// the read step as a no-op, so AUTO ends display empty until armed.
    /// </summary>
    /// <param name="reader">The table reader, or null when unavailable.</param>
    internal void SetTableReader(IGanttTableReader? reader) => _tableReader = reader;

    /// <summary>
    /// Injects the locator that names the chart the active sheet belongs to (ADR-0078 D7).
    /// </summary>
    /// <param name="locator">The locator, or null to keep the historical first-chart snapshot.</param>
    /// <remarks>
    /// With a locator and a chart-aware reader, every snapshot read asks for the ACTIVE chart's
    /// table, so the title, plot dates, scale and size boxes describe the chart the user is looking
    /// at. Without one the reader is used exactly as before, which is what keeps every existing test
    /// and a one-chart workbook on the historical path.
    /// </remarks>
    internal void SetChartLocator(IGanttChartLocator? locator) => _chartLocator = locator;

    /// <summary>
    /// The chart the active sheet names, or <see langword="null"/> when none can be resolved.
    /// </summary>
    /// <returns>The active chart, or <see langword="null"/>.</returns>
    private GanttChartRef? ActiveChart()
    {
#pragma warning disable CA1031 // A locator failure keeps the first-chart snapshot.
        try
        {
            return _chartLocator?.FindActiveChart();
        }
        catch
        {
            return null;
        }
#pragma warning restore CA1031
    }

    /// <summary>
    /// Reconciles the add-in's own protection for the active chart, when a marker was read and a
    /// reconciler was injected (R5.26 D5/D6). Never throws and never renders.
    /// </summary>
    /// <remarks>
    /// The marker is the one the last <see cref="LoadPlotSettingsFromWorkbook"/> read; a refused read
    /// leaves it null and this returns without a host call. The active chart is resolved afresh so
    /// entering a second chart adopts that chart only. A failure in the injected reconciler is
    /// recorded once and does not escape into Excel's event dispatcher.
    /// </remarks>
    private void ReconcileProtection()
    {
        if (_protectionReconciler is not { } reconciler
            || _activeChartProtectsGanttSheet is not bool protects)
        {
            return;
        }

        GanttChartRef? chart = ActiveChart();
        if (chart is null)
        {
            return;
        }

#pragma warning disable CA1031 // The reconcile runs inside Excel events; a failure is recorded.
        try
        {
            _ = reconciler.TryAdopt(chart, protects);
        }
        catch (Exception exception)
        {
            _commandBoundary.WriteTechnicalRecord(
                $"gantt.protection reconcile failed type={exception.GetType().FullName}");
        }
#pragma warning restore CA1031
    }

    /// <summary>
    /// The table reader scoped to the chart the snapshot describes.
    /// </summary>
    /// <returns>The chart-bound reader, or null when no reader is wired at all.</returns>
    /// <remarks>
    /// <b>Chart-bound by construction (plan §16.12).</b> The active chart when the sheet names one,
    /// otherwise the default chart — never the plain reader, whose first-match walk is the silent
    /// wrong target ADR-0078 D4 refuses. A session with no locator (tests, pre-activation) reaches the
    /// same table it always did, because the default chart's table IS the first contract table.
    /// </remarks>
    private ChartScopedTableReader? ActiveTableReader() =>
        _tableReader is null
            ? null
            : new ChartScopedTableReader(_tableReader, ActiveChart() ?? GanttChartContract.DefaultChart);

    /// <summary>
    /// Resolves the chart a chart-targeted ribbon command may act on, refusing the
    /// first-chart fallback (plan §15.5 C7).
    /// </summary>
    /// <param name="chart">The chart to act on, or null on the historical plain path.</param>
    /// <returns>
    /// <see langword="false"/> only when a locator is wired and the active sheet names no chart.
    /// </returns>
    /// <remarks>
    /// The two null states are different facts. No locator at all is the pre-activation and
    /// test path this service has always had, and it keeps the plain read. A locator that names
    /// no chart means the user is on a sheet that carries none, and the host's own table walk
    /// would then act on the workbook's FIRST chart — the silent wrong target ADR-0078 D4
    /// refuses. <see cref="GanttRibbon"/> wires the locator on activation, so a live session is
    /// always in the second state.
    /// </remarks>
    private bool TryGetChartTarget(out GanttChartRef? chart)
    {
        chart = ActiveChart();
        return chart is not null || _chartLocator is null;
    }

    /// <summary>
    /// Returns the rows the last pass or projection read (R5.23).
    /// </summary>
    /// <returns>The cached rows; empty before the first read.</returns>
    /// <remarks>
    /// The change-path type heal uses this as its pre-edit baseline: the sheet no longer
    /// holds the previous <c>Type</c>, and a selection change never moves this cache, so
    /// it still describes the rows as the last render saw them when the heal runs.
    /// </remarks>
    internal IReadOnlyList<GanttRowDto> GetLastTableRows() => _lastTableRows;

    /// <summary>
    /// Gets the singleton instance for the current Excel session. Creates the
    /// service on first access; the ribbon handle, the application adapter, and
    /// the log source may all be absent until the host injects them.
    /// </summary>
    internal static RibbonStateService Instance
    {
        get
        {
            lock (_instanceGate)
            {
                _instance ??= new RibbonStateService();
                return _instance;
            }
        }
    }

    /// <summary>
    /// Publishes the RibbonUI handle Excel supplied to the <c>onLoad</c>
    /// callback, so later refreshes can invalidate the Ribbon. A null handle
    /// clears the reference; this never throws, because a throwing
    /// <c>onLoad</c> breaks the Ribbon.
    /// </summary>
    /// <param name="ribbon">The RibbonUI handle, or null when Excel supplied none.</param>
    internal void SetRibbon(IRibbonUI? ribbon) => _ribbon = ribbon;

    /// <summary>
    /// Returns the RibbonUI handle published by the most recent
    /// <c>onLoad</c> callback, for test verification only.
    /// </summary>
    internal IRibbonUI? GetRibbon() => _ribbon;

    /// <summary>
    /// Injects the Excel application adapter that supplies the workbook fact and
    /// workbook-state events. A null adapter leaves the fact at its previous
    /// value and subscribes no events.
    /// </summary>
    /// <param name="adapter">The application adapter, or null when unavailable.</param>
    internal void SetApplicationAdapter(IExcelApplicationAdapter? adapter) => _applicationAdapter = adapter;

    /// <summary>
    /// Returns the adapter <see cref="Activate"/> would subscribe, for test
    /// verification only. A test asserts the adapter it injected survives
    /// activation; that is the contract that keeps the suite independent of
    /// whatever Excel instance the machine happens to have open.
    /// </summary>
    internal IExcelApplicationAdapter? GetApplicationAdapter() => _applicationAdapter;

    /// <summary>Coalesces a successful command/configuration write into the automatic refresh queue.</summary>
    /// <remarks>
    /// <para>
    /// Uses the command window rather than the cell-edit window: the command's writes are
    /// already committed, so there is no user burst left to absorb and the full cell
    /// window was 300ms of dead time between the click and the plot.
    /// </para>
    /// <para>
    /// The chart the command acted on travels with the request. Without it the scheduled pass had
    /// no chart, and the timer fell back to the historical first-match pass, so every automatic
    /// refresh rebuilt the workbook's first chart while the user was editing a duplicate (owner
    /// report 2026-11-30). Resolving here, at schedule time, keeps the answer the command itself
    /// saw rather than reading the active sheet again after the debounce.
    /// </para>
    /// </remarks>
    internal void ScheduleAutomaticRefresh() => _eventWiring?.ScheduleCommandRefresh(ActiveChart());

    /// <summary>
    /// Injects the log-availability source that supplies the second state fact.
    /// A null source leaves the fact at its previous value; the delegate is
    /// invoked inside <see cref="Refresh"/> only, never by a getter.
    /// </summary>
    /// <param name="source">
    /// Returns true when the log exposes an active file path, or null when the
    /// fact is not determinable (which keeps the previous value).
    /// </param>
    internal void SetLogAvailabilitySource(Func<bool?>? source) => _logAvailabilitySource = source;

    /// <summary>
    /// Sets the plot-start end to the state Excel reports (fix plan ruling 2:
    /// the checkbox honours Excel's pressed state rather than blindly
    /// toggling). Entering AUTO keeps the last explicit date in memory so it
    /// is restored when the user returns to explicit, and persists DataRange
    /// immediately. Unchecking AUTO seeds the edit box from the CURRENT plot
    /// bound (the month-snapped chart bound the AUTO box was displaying, per
    /// the owner ruling 2026-10-08) â€” never from the stale stored date â€” and
    /// persists Explicit immediately, so the next Refresh renders exactly
    /// what the box shows and no volatile "armed but unpersisted" window
    /// remains. Only when no current bound is known does the uncheck arm the
    /// edit box without persisting, because an Explicit mode with no date
    /// would break the next Refresh. A stored explicit date is read only
    /// after a user edit: a valid edit replaces it, an invalid edit reverts
    /// to it. Never refreshes the chart.
    /// </summary>
    /// <param name="pressed">True when Excel reports the AUTO box checked.</param>
    internal void SetPlotStartAuto(bool pressed)
    {
        RibbonState previous = _state;
        if (pressed)
        {
            _state = _state with
            {
                PlotStartAuto = true,

                // Entering AUTO preserves the typed date in memory (fix plan
                // ruling 1): it is no longer cleared, so the disabled edit box
                // keeps showing it until the effective-date derivation replaces
                // it, and returning to explicit restores it.
                PlotStartDate = _state.PlotStartDate,
                EffectivePlotStartDate = _state.EffectivePlotStartDate,
            };
        }
        else
        {
            // Leaving AUTO: seed BOTH the stored and the display date from
            // the current plot bound when one is known. The stored date is
            // deliberately NOT reused: it may predate the latest data, and
            // the box was showing the bound, so Explicit must start from
            // what the user saw. A parseable bound (always dd/MM-yy from
            // the derivation, but parsed defensively) persists at once.
            if (PlotRangeResolver.TryParsePlotDate(_state.EffectivePlotStartDate, out DateOnly bound))
            {
                string seeded = GanttDateFormatting.FormatDdMMMyy(bound);

                // The seeded start is checked against the finish BEFORE the
                // state is committed, for the same reason as the date commit:
                // an inverted range must not reach ValidateSettings.
                if (!TryAcceptExplicitStart(seeded, out string? warning))
                {
                    PresentWarning(warning!);
                    InvalidatePlotDateRow(PlotDateRow.Start);
                    return;
                }

                _state = _state with
                {
                    PlotStartAuto = false,
                    PlotStartDate = seeded,
                    EffectivePlotStartDate = seeded,
                };
            }
            else
            {
                _state = _state with
                {
                    PlotStartAuto = false,
                    PlotStartDate = _state.PlotStartDate,
                    EffectivePlotStartDate = _state.PlotStartDate,
                };

                if (string.IsNullOrWhiteSpace(_state.PlotStartDate))
                {
                    // Nothing coherent to persist yet: the date commit owns the
                    // Explicit write. The row is still invalidated so the
                    // unchecked box and the enabled edit box repaint; without this
                    // the click's visual state never lands because ribbon getters
                    // only re-query on invalidate.
                    InvalidatePlotDateRow(PlotDateRow.Start);
                    return;
                }
            }
        }

        // R5.1a: a refused write restores the row, so the box cannot show a
        // date the workbook does not hold.
        if (!TryPersistPlotRange())
        {
            _state = previous;
        }

        InvalidatePlotDateRow(PlotDateRow.Start);
    }

    /// <summary>
    /// Toggles the plot-start end between automatic (derived from the data)
    /// and explicit (the stored date). Retained for contract tests; the
    /// Excel-facing path is <see cref="SetPlotStartAuto(bool)"/>.
    /// </summary>
    internal void TogglePlotStartAuto() => SetPlotStartAuto(!_state.PlotStartAuto);

    /// <summary>
    /// Sets the plot-finish end to the state Excel reports (fix plan ruling 2:
    /// the checkbox honours Excel's pressed state rather than blindly
    /// toggling). Entering AUTO keeps the last explicit date in memory so it
    /// is restored when the user returns to explicit, and persists DataRange
    /// immediately. Unchecking AUTO seeds the edit box from the CURRENT plot
    /// bound (the month-snapped chart bound the AUTO box was displaying, per
    /// the owner ruling 2026-10-08) â€” never from the stale stored date â€” and
    /// persists Explicit immediately, so the next Refresh renders exactly
    /// what the box shows and no volatile "armed but unpersisted" window
    /// remains. Only when no current bound is known does the uncheck arm the
    /// edit box without persisting, because an Explicit mode with no date
    /// would break the next Refresh. A stored explicit date is read only
    /// after a user edit: a valid edit replaces it, an invalid edit reverts
    /// to it. Never refreshes the chart.
    /// </summary>
    /// <param name="pressed">True when Excel reports the AUTO box checked.</param>
    internal void SetPlotFinishAuto(bool pressed)
    {
        RibbonState previous = _state;
        if (pressed)
        {
            _state = _state with
            {
                PlotFinishAuto = true,
                PlotFinishDate = _state.PlotFinishDate,
                EffectivePlotFinishDate = _state.EffectivePlotFinishDate,
            };
        }
        else
        {
            // Leaving AUTO: seed BOTH the stored and the display date from
            // the current plot bound when one is known (see the start-end
            // note above for why the stored date is not reused).
            if (PlotRangeResolver.TryParsePlotDate(_state.EffectivePlotFinishDate, out DateOnly bound))
            {
                string seeded = GanttDateFormatting.FormatDdMMMyy(bound);

                // The symmetric check: see SetPlotStartAuto for why the range
                // is checked BEFORE the state is committed.
                if (!TryAcceptExplicitFinish(seeded, out string? warning))
                {
                    PresentWarning(warning!);
                    InvalidatePlotDateRow(PlotDateRow.Finish);
                    return;
                }

                _state = _state with
                {
                    PlotFinishAuto = false,
                    PlotFinishDate = seeded,
                    EffectivePlotFinishDate = seeded,
                };
            }
            else
            {
                _state = _state with
                {
                    PlotFinishAuto = false,
                    PlotFinishDate = _state.PlotFinishDate,
                    EffectivePlotFinishDate = _state.PlotFinishDate,
                };

                if (string.IsNullOrWhiteSpace(_state.PlotFinishDate))
                {
                    // Nothing coherent to persist yet: the date commit owns the
                    // Explicit write. The row is still invalidated so the
                    // unchecked box and the enabled edit box repaint; without this
                    // the click's visual state never lands because ribbon getters
                    // only re-query on invalidate.
                    InvalidatePlotDateRow(PlotDateRow.Finish);
                    return;
                }
            }
        }

        // R5.1a: a refused write restores the row, so the box cannot show a
        // date the workbook does not hold.
        if (!TryPersistPlotRange())
        {
            _state = previous;
        }

        InvalidatePlotDateRow(PlotDateRow.Finish);
    }

    /// <summary>
    /// Toggles the plot-finish end between automatic (derived from the data)
    /// and explicit (the stored date). Retained for contract tests; the
    /// Excel-facing path is <see cref="SetPlotFinishAuto(bool)"/>.
    /// </summary>
    internal void TogglePlotFinishAuto() => SetPlotFinishAuto(!_state.PlotFinishAuto);

    /// <summary>
    /// The picker seam for the plot-date calendar buttons (R5.1a). Virtual so a
    /// headless test can answer with a date, exactly as
    /// <see cref="ShowWarningsPanelDialog"/> and <see cref="ShowThemeSettingsDialog()"/>
    /// are substituted — and so no test builds a WinForms control off the STA thread.
    /// </summary>
    /// <param name="request">The month, bounds and caption to open with.</param>
    /// <returns>The picked date, or null when the user cancelled.</returns>
    protected virtual DateOnly? ShowPlotDatePicker(PlotDatePickerRequest request) =>
        PlotDatePickerForm.Show(request);

    /// <summary>Opens the start-date calendar and commits the picked date (R5.1a).</summary>
    internal void PickPlotStartDate() => PickPlotDate(PlotDateRow.Start);

    /// <summary>Opens the finish-date calendar and commits the picked date (R5.1a).</summary>
    internal void PickPlotFinishDate() => PickPlotDate(PlotDateRow.Finish);

    /// <summary>
    /// Shows the picker for one end and commits the result through the normal
    /// date setter, so parse, inversion check, persistence and scheduling stay one
    /// path.
    /// </summary>
    /// <param name="row">The end being edited.</param>
    /// <remarks>
    /// Bounds come from the opposite end's EFFECTIVE date, which is what the
    /// disabled box already shows; the calendar therefore cannot normally offer an
    /// inverted pair, and the commit-time check still guards the keyboard path. A
    /// cancelled dialog, or a pick equal to the date already in force, changes
    /// nothing: no state, no write, no pass, no invalidation.
    /// </remarks>
    private void PickPlotDate(PlotDateRow row)
    {
        bool start = row == PlotDateRow.Start;
        if (start ? _state.PlotStartAuto : _state.PlotFinishAuto)
        {
            // The button is disabled in AUTO mode; a callback that still arrives
            // must not open a picker whose result the row would ignore.
            return;
        }

        string effective = start ? _state.EffectivePlotStartDate : _state.EffectivePlotFinishDate;
        DateOnly initial = PlotRangeResolver.TryParsePlotDate(effective, out DateOnly parsed)
            ? parsed
            : Today();

        string opposite = start ? _state.EffectivePlotFinishDate : _state.EffectivePlotStartDate;
        DateOnly? bound = PlotRangeResolver.TryParsePlotDate(opposite, out DateOnly oppositeDate)
            ? oppositeDate
            : null;
        DateOnly? minimum = start ? null : bound;
        DateOnly? maximum = start ? bound : null;

        PlotDatePickerRequest request = new(
            start ? "Plot start date" : "Plot finish date",
            initial,
            minimum,
            maximum);

        if (ShowPlotDatePicker(request) is not DateOnly picked)
        {
            return;
        }

        string text = GanttDateFormatting.FormatDdMMMyy(picked);
        if (string.Equals(text, effective, StringComparison.Ordinal))
        {
            return;
        }

        if (start)
        {
            SetPlotStartDate(text);
        }
        else
        {
            SetPlotFinishDate(text);
        }
    }

    /// <summary>
    /// Commits a user-typed plot-start date in explicit mode. Parses the exact
    /// plot-date input (dd-MMM-yy, dd/MM/yyyy legacy, plus the bare Excel serial
    /// the edit box echoes back), normalises it to dd-MMM-yy for storage, and
    /// pivots the start end to Explicit.
    /// <para>
    /// R5.1a D5: a blank entry is a SILENT revert — the stored date and the mode
    /// are untouched, nothing is written and nothing is scheduled — because
    /// clearing a box is "no input", not an instruction to switch the end to
    /// Auto (which would be a settings round-trip plus a full rebuild, and would
    /// duplicate the Auto checkbox beside it).
    /// </para>
    /// <para>
    /// R5.1a D6: the inversion check runs before the state commit, before the
    /// write and before any pass is scheduled, so a refused pair never reaches
    /// the workbook or the renderer. A successful commit persists the plot-range
    /// keys and schedules the coalesced automatic pass (R5.1a D1); a refused
    /// write restores the previous row, so the box never shows a date the
    /// workbook does not hold.
    /// </para>
    /// </summary>
    /// <param name="dateText">The user-entered explicit plot start date text.</param>
    internal void SetPlotStartDate(string dateText)
    {
        if (string.IsNullOrWhiteSpace(dateText))
        {
            InvalidatePlotDateRow(PlotDateRow.Start);
            return;
        }

        if (!PlotRangeResolver.TryParsePlotDate(dateText, out DateOnly parsed))
        {
            // R5.1 D3: a mode-change warning follows the R2.6 message
            // discipline -- it says what was wrong and what to do. Silently
            // reverting leaves the user pressing OK on a box that never
            // took their value, with nothing to say why.
            PresentWarning(
                $"'{dateText}' is not a plot start date. Use dd-MMM-yy, for example 10-Jan-26. "
                + "The previous start date has been kept.");
            InvalidatePlotDateRow(PlotDateRow.Start);
            return;
        }

        string normalised = GanttDateFormatting.FormatDdMMMyy(parsed);

        // The range is checked BEFORE the state is committed, so an inverted
        // range changes neither the in-memory state nor the workbook, and it
        // never reaches the write or the refresh.
        if (!TryAcceptExplicitStart(normalised, out string? warning))
        {
            PresentWarning(warning!);
            InvalidatePlotDateRow(PlotDateRow.Start);
            return;
        }

        RibbonState previous = _state;
        _state = _state with
        {
            PlotStartAuto = false,
            PlotStartDate = normalised,
            EffectivePlotStartDate = normalised,
        };

        if (!TryPersistPlotRange())
        {
            _state = previous;
        }

        InvalidatePlotDateRow(PlotDateRow.Start);
    }

    /// <summary>
    /// Accepts a candidate explicit plot-start date, or refuses it because it
    /// would invert the range.
    /// </summary>
    /// <param name="normalisedStart">The candidate start date, formatted for storage.</param>
    /// <param name="warning">The user-facing message when the candidate is refused.</param>
    /// <returns>Whether the candidate may be committed.</returns>
    /// <remarks>
    /// R5.1a D6: the check reads the finish end's <b>effective</b> date, not its
    /// stored date and not only when that end is explicit. In explicit mode the
    /// effective date is the stored one; in AUTO mode it is the data-derived
    /// date the disabled box is already displaying. The rule therefore matches
    /// what the user can see, and an explicit start later than the derived
    /// finish is refused here instead of failing an entire refresh later with
    /// <c>StartAfterFinish</c>.
    /// <para>
    /// When the opposite end has no readable date — a freshly initialised
    /// workbook with an AUTO finish and no data — there is nothing to invert
    /// against, so the commit proceeds.
    /// </para>
    /// </remarks>
    private bool TryAcceptExplicitStart(string normalisedStart, out string? warning) =>
        PlotRangeProjection.TryAcceptExplicitStart(_state, normalisedStart, out warning);

    /// <summary>
    /// Accepts a candidate explicit plot-finish date, or refuses it because it
    /// would invert the range. The symmetric counterpart of
    /// <see cref="TryAcceptExplicitStart"/>.
    /// </summary>
    /// <param name="normalisedFinish">The candidate finish date, formatted for storage.</param>
    /// <param name="warning">The user-facing message when the candidate is refused.</param>
    /// <returns>Whether the candidate may be committed.</returns>
    /// <remarks>
    /// R5.1a D6: the start end is read from its <b>effective</b> date, so an
    /// explicit finish before the data-derived start is refused here instead of
    /// failing the whole refresh later with <c>StartAfterFinish</c>. See
    /// <see cref="TryAcceptExplicitStart"/>.
    /// </remarks>
    private bool TryAcceptExplicitFinish(string normalisedFinish, out string? warning) =>
        PlotRangeProjection.TryAcceptExplicitFinish(_state, normalisedFinish, out warning);

    /// <summary>
    /// Shows a user-facing warning, degrading to silence when the host refuses
    /// to present one. A dialog failure must never turn a completed command
    /// into an escaping exception.
    /// </summary>
    /// <param name="message">The message to present.</param>
    private void PresentWarning(string message)
    {
        // CA1031: a presenter failure is outside command behaviour.
#pragma warning disable CA1031
        try
        {
            // The NON-MODAL presenter, deliberately: these warnings are
            // raised from a ribbon editBox callback, where a modal dialog
            // would hold the Excel UI thread until it is dismissed.
            _warningPresenter(message);
        }
        catch
        {
            // Intentionally empty: the state change already happened; only the
            // message is lost.
        }
#pragma warning restore CA1031
    }

    /// <summary>
    /// Writes a message to Excel's status bar, non-modally.
    /// </summary>
    /// <param name="message">The message to show.</param>
    /// <remarks>
    /// A status-bar write is a presentation, not a state change, so it
    /// invalidates nothing: the ribbon's enabled states are unaffected by a
    /// message. The write is best-effort -- a host that refuses it loses the
    /// message, nothing more.
    /// </remarks>
    internal static void WriteStatusBar(string message)
    {
        ArgumentNullException.ThrowIfNull(message);

        IExcelApplicationAdapter? adapter = Instance._applicationAdapter;
        if (adapter is null)
        {
            return;
        }

        // CA1031: a failing status-bar write is outside command behaviour; it
        // degrades to no message.
#pragma warning disable CA1031
        try
        {
            adapter.ShowStatusBar(message);
        }
        catch
        {
            // Intentionally empty: the message is lost; the state is not.
        }
#pragma warning restore CA1031
    }

    /// <summary>
    /// Gets whether Excel's status bar is visible, or <see langword="null"/> when unknown.
    /// </summary>
    /// <returns>
    /// The adapter's measured fact, or <see langword="null"/> when no adapter is attached. A
    /// caller routing an advisory message treats unknown as visible (the non-modal channel).
    /// </returns>
    /// <remarks>ADR-0020 D4: visibility is the user's setting, so a confirmation shown there must
    /// not be the only channel a user who hid the status bar would see (R6.8 D9-5).</remarks>
    internal bool? IsStatusBarVisible() => _applicationAdapter?.IsStatusBarVisible();

    /// <summary>Clears any add-in status-bar text so Excel resumes its automatic status.</summary>
    /// <remarks>Called after a successful refresh so a stale refusal message cannot persist.</remarks>
    internal static void ClearStatusBar()
    {
        IExcelApplicationAdapter? adapter = Instance._applicationAdapter;
        if (adapter is null)
        {
            return;
        }

#pragma warning disable CA1031
        try
        {
            adapter.ClearStatusBar();
        }
        catch
        {
            // Intentionally empty: clearing is best-effort.
        }
#pragma warning restore CA1031
    }

    /// <summary>
    /// Commits a user-typed plot-finish date in explicit mode. Parses the exact
    /// plot-date input (dd-MMM-yy, dd/MM/yyyy legacy, plus the bare Excel serial
    /// the edit box echoes back), normalises it to dd-MMM-yy for storage, and
    /// pivots the finish end to Explicit.
    /// <para>
    /// R5.1a D5: a blank entry is a silent revert, exactly as on the start end.
    /// </para>
    /// <para>
    /// R5.1a D6: the inversion check runs before the state commit, the write and
    /// any pass scheduling; a refused write restores the previous row.
    /// </para>
    /// </summary>
    /// <param name="dateText">The user-entered explicit plot finish date text.</param>
    internal void SetPlotFinishDate(string dateText)
    {
        if (string.IsNullOrWhiteSpace(dateText))
        {
            InvalidatePlotDateRow(PlotDateRow.Finish);
            return;
        }

        if (!PlotRangeResolver.TryParsePlotDate(dateText, out DateOnly parsed))
        {
            // R5.1 D3: the same actionable warning the start date gives. See
            // SetPlotStartDate for why a silent revert is not enough.
            PresentWarning(
                $"'{dateText}' is not a plot finish date. Use dd-MMM-yy, for example 10-Jan-26. "
                + "The previous finish date has been kept.");
            InvalidatePlotDateRow(PlotDateRow.Finish);
            return;
        }

        string normalised = GanttDateFormatting.FormatDdMMMyy(parsed);

        // The symmetric check: see SetPlotStartDate for why the range is
        // checked BEFORE the state is committed rather than left to
        // ValidateSettings.
        if (!TryAcceptExplicitFinish(normalised, out string? warning))
        {
            PresentWarning(warning!);
            InvalidatePlotDateRow(PlotDateRow.Finish);
            return;
        }

        RibbonState previous = _state;
        _state = _state with
        {
            PlotFinishAuto = false,
            PlotFinishDate = normalised,
            EffectivePlotFinishDate = normalised,
        };

        if (!TryPersistPlotRange())
        {
            _state = previous;
        }

        InvalidatePlotDateRow(PlotDateRow.Finish);
    }

    /// <summary>
    /// Commits a user-selected plot time scale (R5.2). The value is validated
    /// against the closed <see cref="GanttTimeScale"/> set, so an unknown scale
    /// is refused rather than defaulted: a silently wrong scale would redraw the
    /// whole period band with the wrong calendar unit.
    /// <para>
    /// The month band carries two label forms, so the dropdown's two Month rows
    /// name one explicitly through <paramref name="periodLabelFormat"/>. A
    /// suffix-less selection (<c>Quarter</c>, <c>Week</c>) passes null and takes
    /// the scale's canonical form; a named form the scale cannot carry is
    /// refused rather than coerced, and an incompatible stored form is
    /// normalised, so the stored pair the catalogue reader validates is always
    /// one the dropdown could have produced.
    /// </para>
    /// Persists through the injected catalogue writer so it survives a
    /// close/reopen, and updates the in-memory state immediately since the
    /// commit happens outside a workbook load. Never refreshes the chart: the
    /// next Refresh chart applies the stored scale.
    /// </summary>
    /// <param name="timeScale">The selected scale, or null when the dropdown reported none.</param>
    /// <param name="periodLabelFormat">
    /// The explicitly selected label format, or null when the selection names
    /// only the scale.
    /// </param>
    internal void SetTimeScale(GanttTimeScale? timeScale, GanttPeriodLabelFormat? periodLabelFormat = null)
    {
        if (timeScale is not GanttTimeScale scale)
        {
            return;
        }

        // A named form the scale cannot carry is refused, not coerced: storing
        // it would write a pair the catalogue reader rejects.
        if (periodLabelFormat is GanttPeriodLabelFormat requested
            && !GanttChartSettings.IsCompatible(scale, requested))
        {
            return;
        }

        // The pair is normalised here, not at persist time, so the dropdown and
        // the stored setting agree the moment the selection changes.
        GanttPeriodLabelFormat format = periodLabelFormat is GanttPeriodLabelFormat selected
            ? selected
            : GanttChartSettings.IsCompatible(scale, _state.PeriodLabelFormat)
                ? _state.PeriodLabelFormat
                : PlotRangeProjection.CanonicalPeriodLabelFormat(scale);

        _state = _state with { TimeScale = scale, PeriodLabelFormat = format };

        // R5.1a: the layout commit carries only the layout keys, so it cannot
        // rewrite the plot dates from a stale snapshot. A refused write leaves
        // the in-memory value standing and tells the user (TryWriteSettings).
        _ = TryPersistPlotLayout();

        Invalidate();
    }

    /// <summary>
    /// Commits the duration display mode (R5.25).
    /// </summary>
    /// <param name="mode">The selected mode, or null when the control reported none.</param>
    /// <remarks>
    /// The mode is chart presentation, so the write goes through the same chart-scoped
    /// path every other ribbon setting uses (ADR-0078 D5): a duplicated chart keeps its own
    /// value and the default chart writes the global row. A refused write restores the
    /// in-memory value and tells the user; a successful one schedules the coalesced pass,
    /// so the `Duration` column re-reads in the new mode without a manual Refresh.
    /// </remarks>
    internal void SetDurationMode(GanttDurationMode? mode)
    {
        if (mode is not GanttDurationMode selected)
        {
            return;
        }

        if (selected == _state.DurationMode)
        {
            // Nothing to write, but Excel caches the label and both pressed states from the last
            // invalidation. A ribbon showing the wrong mode must still be repainted, or the user
            // cannot re-select the mode the control claims is already active (live defect
            // 2026-12-02: the working-day mode rendered but the toggles read calendar days).
            RepaintDurationModeControls();
            return;
        }

        GanttDurationMode previous = _state.DurationMode;
        _state = _state with { DurationMode = selected };

        if (!TryWriteSettings(
                new Dictionary<string, string>(StringComparer.Ordinal)
                {
                    [GanttDurationModes.SettingKey] = selected.ToString(),
                },
                "The duration display mode could not be saved."))
        {
            // The refusal restored the previous mode, so the three controls must show that value
            // again rather than the one the user just picked.
            _state = _state with { DurationMode = previous };
            RepaintDurationModeControls();
            return;
        }

        RepaintDurationModeControls();
    }

    /// <summary>
    /// Re-asks the ribbon for the duration split button's label and both toggles' pressed state (R5.25).
    /// </summary>
    /// <remarks>
    /// Excel re-queries <c>getLabel</c> and <c>getPressed</c> only on an invalidation, and a
    /// <c>toggleButton</c> is independent rather than a radio member, so a click that unpicks it
    /// leaves the pair visibly inconsistent unless it is repainted. The mode is written from the
    /// split primary, either toggle and the workbook read, so all three go through this one method
    /// and cannot drift apart.
    /// </remarks>
    internal void RepaintDurationModeControls()
    {
        InvalidateControl(RibbonControlIds.DurationModePrimary);
        InvalidateControl(RibbonControlIds.DurationModeCalendar);
        InvalidateControl(RibbonControlIds.DurationModeWorking);
    }

    /// <summary>
    /// Opens the Work day settings dialog and writes its calendar on OK (R5.25).
    /// </summary>
    /// <returns><see langword="true"/> when a calendar was written.</returns>
    /// <remarks>
    /// The dialog edits the workbook-global week and holiday list, so both keys go through
    /// <see cref="WriteSettingsForActiveChart"/> and
    /// <see cref="GanttWorkbookSettings.WorkbookGlobalKeys"/> routes them to the global rows
    /// even when a duplicated chart is active. Cancel performs no write and no refresh.
    /// </remarks>
    internal bool ShowWorkdaySettingsDialog()
    {
        if (_catalogueReader is not { } reader || _catalogueWriter is null)
        {
            PresentWarning("The work day settings are unavailable because the workbook configuration is not connected.");
            return false;
        }

        // CA1031: this runs from a ribbon callback, where an escaping exception surfaces as
        // a host error dialog.
#pragma warning disable CA1031
        try
        {
            ConfigReadOutcome outcome = reader.Read();
            if (!outcome.Succeeded
                || !WorkingCalendarSettings.TryResolve(outcome.Settings, out _, out WorkingDayCalendar? calendar)
                || calendar is null)
            {
                PresentWarning("The working calendar could not be read. Repair the configuration, then try again.");
                return false;
            }

            // R5.25: the form displays dates through the workbook's own authority, so the
            // stored setting is passed in rather than the dialog hardcoding a pattern. A
            // future user-selectable format extends GanttDateFormatting, not this dialog.
            // ADR-0078 D7: DateDisplayFormat is chart presentation, so a duplicated chart's
            // override wins over the global row — the same overlay the plot rows read. The
            // calendar keys stay global, so their resolve below keeps using the global map.
            GanttChartRef? activeChart = ActiveChart();
            IReadOnlyDictionary<string, string> displaySettings = activeChart is null
                ? outcome.Settings
                : outcome.SettingsFor(activeChart.Id);
            GanttDateDisplayFormat dateFormat = GanttChartSettings.TryParseDateDisplayFormat(
                displaySettings.TryGetValue("DateDisplayFormat", out string? formatText)
                    ? formatText
                    : null,
                out GanttDateDisplayFormat parsedFormat)
                ? parsedFormat
                : GanttDateDisplayFormat.DdMMMyy;

            // The preview leads with the range the chart is currently plotting, so a pending
            // week shows its effect on the user's own chart, not only on the fixed examples.
            DateOnly? chartStart = PlotRangeResolver.TryParsePlotDate(
                _state.EffectivePlotStartDate, out DateOnly parsedStart)
                ? parsedStart
                : null;
            DateOnly? chartFinish = PlotRangeResolver.TryParsePlotDate(
                _state.EffectivePlotFinishDate, out DateOnly parsedFinish)
                ? parsedFinish
                : null;

            WorkdaySettingsDraft draft = new(calendar.WorkingDays, calendar.Holidays);
            using WorkdaySettingsForm form = new(draft, dateFormat, chartStart, chartFinish);
            return ShowWorkdaySettingsDialog(form) == DialogResult.OK
                && CommitWorkdaySettings(draft, calendar);
        }
        catch
        {
            PresentWarning("The work day settings dialog could not be opened.");
            return false;
        }
#pragma warning restore CA1031
    }

    /// <summary>
    /// Writes the pending work day settings draft as the two workbook-global keys (R5.25).
    /// </summary>
    /// <param name="draft">The pending calendar.</param>
    /// <param name="stored">The calendar the workbook already holds, when known.</param>
    /// <returns>
    /// <see langword="true"/> when the calendar was written, or was already stored unchanged.
    /// </returns>
    /// <remarks>
    /// Extracted from the dialog path so the commit — validation, the exact two keys, the
    /// global routing and the no-write refusal — is testable without a window. A draft with
    /// no working day writes nothing.
    /// <para>
    /// D7: when <paramref name="stored"/> is supplied and the canonical text matches, nothing
    /// is written and no refresh is scheduled. The comparison is canonical-to-canonical, so a
    /// hand-edited but equivalent stored pair also counts as unchanged.
    /// </para>
    /// </remarks>
    internal bool CommitWorkdaySettings(WorkdaySettingsDraft draft, WorkingDayCalendar? stored = null)
    {
        ArgumentNullException.ThrowIfNull(draft);
        if (!draft.TryFormat(out string workingDays, out string holidays, out _))
        {
            return false;
        }

        bool unchanged = stored is not null
            && string.Equals(
                workingDays,
                WorkingCalendarSettings.FormatWorkingDays(stored.WorkingDays),
                StringComparison.Ordinal)
            && string.Equals(
                holidays,
                WorkingCalendarSettings.FormatHolidays(stored.Holidays),
                StringComparison.Ordinal);

        // Short-circuits before the writer, so an unchanged calendar schedules no refresh.
        return unchanged || TryWriteSettings(
            new Dictionary<string, string>(StringComparer.Ordinal)
            {
                [WorkingCalendarSettings.WorkingDaysKey] = workingDays,
                [WorkingCalendarSettings.WorkingHolidaysKey] = holidays,
            },
            "The working calendar could not be saved.");
    }

    /// <summary>Shows the Work day settings dialog. Virtual so a test can bypass the window.</summary>
    /// <param name="dialog">The dialog.</param>
    /// <returns>The dialog's result.</returns>
    protected virtual DialogResult ShowWorkdaySettingsDialog(WorkdaySettingsForm dialog) => dialog.ShowDialog();

    /// <summary>
    /// Commits a user-selected plot margin preset (R5.2). The value is validated
    /// against the closed <see cref="GanttPlotMargin"/> set, so an unknown preset
    /// is refused rather than defaulted. When the preset is
    /// <see cref="GanttPlotMargin.Custom"/>, the currently stored custom
    /// centimetre value is carried through; a preset ignores it. Persists
    /// through the injected catalogue writer. Never refreshes the chart.
    /// </summary>
    /// <param name="margin">The selected margin preset, or null when the combobox reported none.</param>
    internal void SetMargin(GanttPlotMargin? margin)
    {
        if (margin is not GanttPlotMargin selected || _state.IsCustomSize)
        {
            return;
        }

        double customCm = selected == GanttPlotMargin.Custom ? _state.MarginCm : GanttPlotMargins.DefaultCustomCm;
        // Commit first, then re-measure: C# evaluates every `with`
        // initializer against the OLD snapshot, so measuring inside
        // the same expression would read the previous margin and
        // leave the width display one click behind (same two-step
        // shape as SetPreset, so the displayed figure and the
        // rendered plot cannot drift â€” R5.2 D4).
        _state = _state with { Margin = selected, MarginCm = customCm };
        _state = WithMeasurement(_state, MeasurePlot(_hiddenColumns));

        _ = TryPersistPlotLayout();

        Invalidate();
    }

    /// <summary>
    /// Commits a user-entered custom plot margin, in centimetres (R5.2). Used
    /// only when the stored preset is <see cref="GanttPlotMargin.Custom"/>; an
    /// out-of-range value is clamped to the permitted band rather than refused,
    /// so a stale stored value cannot break a Refresh. Persists through the
    /// injected catalogue writer. Never refreshes the chart.
    /// </summary>
    /// <param name="customCm">The custom margin, in centimetres.</param>
    internal void SetMarginCm(double customCm)
    {
        if (_state.IsCustomSize)
        {
            return;
        }

        double clamped = Math.Clamp(customCm, GanttPlotMargins.MinimumCustomCm, GanttPlotMargins.MaximumCustomCm);
        if (!double.IsFinite(clamped))
        {
            clamped = GanttPlotMargins.DefaultCustomCm;
        }

        _state = _state with { MarginCm = clamped };
        // Re-measure after the commit (see SetMargin) so the width
        // display tracks the new margin rather than the previous one.
        _state = WithMeasurement(_state, MeasurePlot(_hiddenColumns));

        _ = TryPersistPlotLayout();

        Invalidate();
    }

    /// <summary>
    /// Commits a user-selected output size preset (R5.2). The value is validated
    /// against the closed <see cref="SizePresets"/> catalogue, so an unknown key
    /// is refused rather than defaulted: a silently wrong preset would render
    /// the chart on the wrong paper. Persists through the injected catalogue
    /// writer and recomputes the width/height displays from the new preset.
    /// Never refreshes the chart.
    /// </summary>
    /// <param name="preset">The selected preset, or null when none was supplied.</param>
    internal void SetPreset(SizePreset? preset)
    {
        if (preset is null)
        {
            return;
        }

        // The preset is committed first: C# evaluates every `with` initializer
        // against the OLD snapshot, so measuring inside the same expression
        // would read the previous (possibly null) preset and leave the width
        // display one click behind. The height comes straight from the preset.
        _state = _state with { Preset = preset, IsCustomSize = SizePresets.IsCustom(preset) };
        _state = WithMeasurement(_state, MeasurePlot(_hiddenColumns));

        _ = TryPersistPlotLayout();

        Invalidate();
    }

    /// <summary>
    /// Switches the size to Custom, adopting the width the user is looking at (R8.9).
    /// </summary>
    /// <remarks>
    /// The prefill is the <b>current composition width</b> — the active preset's width, or
    /// the stored Custom width when Custom is already in force — so a 16:9 user lands on the
    /// width they just saw rather than on a fixed default. A preset width always leaves a
    /// readable plot (it renders today), so the prefill needs no workable-minimum clamp.
    /// </remarks>
    internal void SetCustomSizeMode()
    {
        double widthCm = _state.IsCustomSize
            ? CustomSizeCm.ClampWidth(_state.SizeWidthCm)
            : CurrentCompositionWidthCm();

        _state = _state with
        {
            IsCustomSize = true,
            SizeWidthCm = widthCm,
            Preset = SizePresets.Custom(CustomSizeCm.FromClampedWidth(widthCm)),
        };
        _state = WithMeasurement(_state, MeasurePlot(_hiddenColumns));

        _ = TryPersistPlotLayout();

        Invalidate();
    }

    /// <summary>The composition width currently on screen, in centimetres.</summary>
    private double CurrentCompositionWidthCm() =>
        _state.Preset is { } preset
            ? preset.WidthPt / (10.0 * SizePresets.PointsPerMillimetre)
            : CustomSizeCm.DefaultWidthCm;

    /// <summary>
    /// Commits a custom width in centimetres, clamped to the band and to the smallest
    /// width that leaves a readable plot (R8.9).
    /// </summary>
    /// <param name="widthCm">The width the user typed.</param>
    /// <remarks>
    /// One host measurement serves three jobs: the workable minimum, the new plot width
    /// (computed from the measured panel, not re-measured) and the height mirror. A width
    /// that cannot leave a readable plot is corrected here rather than surfacing as the
    /// factory's shortfall refusal on the next refresh.
    /// </remarks>
    internal void SetSizeWidthCm(double widthCm)
    {
        PlotMeasurement measurement = MeasurePlot(_hiddenColumns);
        double minimumCm = measurement.Measured
            ? measurement.WorkableMinimumWidthPt / (10.0 * SizePresets.PointsPerMillimetre)
            : CustomSizeCm.MinimumCm;
        double clamped = Math.Max(
            CustomSizeCm.ClampWidth(widthCm),
            Math.Max(CustomSizeCm.MinimumCm, minimumCm));

        SizePreset preset = SizePresets.Custom(CustomSizeCm.FromClampedWidth(clamped));
        _state = WithMeasurement(_state with { SizeWidthCm = clamped, Preset = preset }, measurement);
        _state = WithPlotWidth(
            _state,
            measurement.Measured
                ? PlotGeometryResolver.MeasurePlotWidth(
                    preset,
                    measurement.PanelRightPt,
                    measurement.LeftChromePt,
                    measurement.RightChromePt)
                : null);

        _ = TryPersistPlotLayout();
        Invalidate();
    }

    /// <summary>Applies a width the caller computed from a measurement.</summary>
    private static RibbonState WithPlotWidth(RibbonState state, double? widthPt) =>
        widthPt is { } width ? state with { PlotWidthPt = width } : state;

    /// <summary>
    /// Gets the date the start edit box displays for the ribbon
    /// <c>getText</c> getter: the explicit date in explicit mode, the derived
    /// data range start in automatic mode (fix plan ruling 1), or empty when
    /// neither is known. A pure snapshot read.
    /// </summary>
    /// <returns>The display start date, or empty when none.</returns>
    internal virtual string GetPlotStartDate() => _state.EffectivePlotStartDate;

    /// <summary>
    /// Gets the date the finish edit box displays for the ribbon
    /// <c>getText</c> getter: the explicit date in explicit mode, the derived
    /// data range finish in automatic mode (fix plan ruling 1), or empty when
    /// neither is known. A pure snapshot read.
    /// </summary>
    /// <returns>The display finish date, or empty when none.</returns>
    internal virtual string GetPlotFinishDate() => _state.EffectivePlotFinishDate;

    /// <summary>
    /// Gets whether the plot-start end is automatic, for the ribbon
    /// <c>getChecked</c> getter. A pure snapshot read.
    /// </summary>
    /// <returns>True when the start derives from the data.</returns>
    internal virtual bool IsPlotStartAuto() => _state.PlotStartAuto;

    /// <summary>
    /// Gets whether the plot-finish end is automatic, for the ribbon
    /// <c>getChecked</c> getter. A pure snapshot read.
    /// </summary>
    /// <returns>True when the finish derives from the data.</returns>
    internal virtual bool IsPlotFinishAuto() => _state.PlotFinishAuto;

    /// <summary>
    /// Gets the stored plot time scale for the ribbon dropdown's
    /// <c>getSelectedItemIndex</c> getter. A pure snapshot read.
    /// </summary>
    /// <returns>The stored scale.</returns>
    internal virtual GanttTimeScale GetTimeScale() => _state.TimeScale;

    /// <summary>Gets the chart's stored duration display mode (R5.25).</summary>
    /// <returns>The stored mode, defaulting to calendar days before the first read.</returns>
    internal virtual GanttDurationMode GetDurationMode() => _state.DurationMode;

    /// <summary>
    /// Gets the stored period label format. Read alongside
    /// <see cref="GetTimeScale"/> by the ribbon's <c>getSelectedItemIndex</c>
    /// getter: the Month scale owns two dropdown rows (one per label form), so
    /// the selected index is derived from the PAIR, not from the scale alone.
    /// A pure snapshot read.
    /// </summary>
    /// <returns>The stored format.</returns>
    internal virtual GanttPeriodLabelFormat GetPeriodLabelFormat() => _state.PeriodLabelFormat;

    /// <summary>
    /// Gets the stored plot margin preset for the ribbon combobox's
    /// <c>getSelectedItemIndex</c> getter. A pure snapshot read.
    /// </summary>
    /// <returns>The stored margin preset.</returns>
    internal virtual GanttPlotMargin GetMargin() => _state.Margin;

    /// <summary>
    /// Gets the stored custom margin, in centimetres, for the ribbon's custom
    /// margin display. A pure snapshot read.
    /// </summary>
    /// <returns>The stored custom margin.</returns>
    internal virtual double GetMarginCm() => _state.MarginCm;

    /// <summary>
    /// Gets the stored output size preset for the ribbon preset buttons'
    /// pressed-state getter. A pure snapshot read.
    /// </summary>
    /// <returns>The stored preset, or null when the workbook names none.</returns>
    internal virtual SizePreset? GetPreset() => _state.Preset;

    /// <summary>Gets whether the stored size is Custom (R8.9).</summary>
    internal virtual bool IsCustomSize() => _state.IsCustomSize;

    /// <summary>Gets the width the size box shows, in centimetres (R8.9).</summary>
    /// <remarks>
    /// Owner ruling 2026-11-27: the box replaced the width readout, so a preset must show
    /// that preset's live width - the figure the readout used to show - and the box is
    /// disabled then, so nothing reads the text back. In Custom the box shows the stored
    /// width being edited, which the setter has already clamped and reconciled with the
    /// measured panel.
    /// </remarks>
    internal virtual double GetSizeWidthCm() =>
        _state.IsCustomSize ? _state.SizeWidthCm : CurrentCompositionWidthCm();

    /// <summary>
    /// Gets the measured live plot height in centimetres — the <c>SizeHeightCm</c> mirror
    /// (R8.9 D11). It is a read of the measurement's cache, never an input.
    /// </summary>
    internal virtual double GetLiveHeightCm() => _state.SizeHeightCm;

    /// <summary>Gets the composition width in points, for the readout.</summary>
    internal virtual double? GetPageWidthPt() => _state.Preset?.WidthPt;

    /// <summary>Gets the measured live plot height in points, for the readout.</summary>
    internal virtual double? GetPageHeightPt() => _state.PlotHeightPt;

    /// <summary>Gets the live composition width in centimetres, for the readout.</summary>
    internal virtual string GetPageWidthCm() => FormatPageCm(_state.Preset?.WidthPt);

    /// <summary>Gets the measured live plot height in centimetres, for the readout.</summary>
    /// <remarks>
    /// The height is a measurement (R8.9 D11), never a stored page dimension, so a preset
    /// shows the height its rows actually produce. Empty until a measurement exists.
    /// </remarks>
    internal virtual string GetPageHeightCm() => FormatPageCm(_state.PlotHeightPt);

}
