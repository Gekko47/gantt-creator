using System.Globalization;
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
internal class RibbonStateService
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

    /// <summary>
    /// Gets a value indicating whether a refresh has completed since the workbook state
    /// last changed (R8.8). The Export PNG command consumes it to decide whether the chart
    /// it would export matches the sheet: false after a workbook switch or before the first
    /// completed render, true after one. Workbook-scoped like the warnings snapshots.
    /// </summary>
    internal bool ChartRenderCurrent { get; private set; }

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
    private IReadOnlyList<SceneWarning> _lastSuccessfulSceneWarnings = [];
    private IReadOnlyList<GanttValidationIssue> _currentValidationIssues = [];
    private DateTimeOffset? _lastSuccessfulRenderAtUtc;

    /// <summary>
    /// Replaces the command boundary the setting writers report through. A test
    /// passes a boundary with a capturing presenter, because the production
    /// boundary shows a modal dialog and a headless run of a failing persist
    /// would block forever waiting for it to be dismissed.
    /// </summary>
    /// <param name="boundary">The boundary to use; the session singleton when null.</param>
    internal void SetCommandBoundary(CommandBoundary? boundary) =>
        _commandBoundary = boundary ?? CommandBoundary.Instance;

    /// <summary>Stores warnings only after a complete successful render.</summary>
    internal void UpdateWarnings(IReadOnlyList<SceneWarning> warnings)
    {
        ArgumentNullException.ThrowIfNull(warnings);
        _lastSuccessfulSceneWarnings = [.. warnings];
        _lastSuccessfulRenderAtUtc = DateTimeOffset.UtcNow;
    }

    /// <summary>Gets warnings from the most recent successful render.</summary>
    internal IReadOnlyList<SceneWarning> GetLastSuccessfulSceneWarnings() => _lastSuccessfulSceneWarnings;

    internal DateTimeOffset? GetLastSuccessfulRenderAtUtc() => _lastSuccessfulRenderAtUtc;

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

    internal void UpdateCurrentValidationIssues(IReadOnlyList<GanttValidationIssue> issues)
    {
        ArgumentNullException.ThrowIfNull(issues);
        _currentValidationIssues = [.. issues];
    }

    internal IReadOnlyList<GanttValidationIssue> GetCurrentValidationIssues() => _currentValidationIssues;

    /// <summary>Opens the read-only list for the last successful rendered scene.</summary>
    internal void ShowWarningsPanel()
    {
        using WarningsPanelForm dialog = new(
            _lastSuccessfulSceneWarnings, _lastSuccessfulRenderAtUtc, _currentValidationIssues);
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

    private static string FormatPageCm(double? pt) =>
        pt is { } value
            ? (value / (10.0 * SizePresets.PointsPerMillimetre)).ToString("F2", CultureInfo.InvariantCulture)
            : string.Empty;

    /// <summary>
    /// Gets the plot width the resolver would derive, for the ribbon's
    /// read-only Width display (R5.2). A pure snapshot read.
    /// </summary>
    /// <returns>The plot width in points, or empty when no preset is known.</returns>
    internal virtual string GetPlotWidth() => _state.PlotWidthPt?.ToString("F2", CultureInfo.InvariantCulture) ?? string.Empty;

    /// <summary>
    /// Gets the plot height the resolver would derive, for the ribbon's
    /// read-only Height display (R5.2). A pure snapshot read.
    /// </summary>
    /// <returns>The plot height in points, or empty when no preset is known.</returns>
    internal virtual string GetPlotHeight() => _state.PlotHeightPt?.ToString("F2", CultureInfo.InvariantCulture) ?? string.Empty;

    /// <summary>
    /// One panel measurement's facts: the plot width it produces, the measured row-driven
    /// plot height, and the measured inputs a width change needs to recompute both.
    /// </summary>
    /// <param name="WidthPt">The plot width in points, or null when no measurement is possible.</param>
    /// <param name="HeightPt">The measured live plot height in points, or null when none.</param>
    /// <param name="PanelRightPt">The measured table right edge, in points.</param>
    /// <param name="LeftChromePt">The left chrome the width subtraction uses, in points.</param>
    /// <param name="RightChromePt">The right chrome (margin and outer padding), in points.</param>
    /// <remarks>
    /// The height is the live plot's own height, which is exactly what the owner ruled the
    /// stored <c>SizeHeightCm</c> must mirror: "read live from the plot". It is not a page
    /// dimension and not an export canvas.
    /// </remarks>
    private readonly record struct PlotMeasurement(
        double? WidthPt,
        double? HeightPt,
        double PanelRightPt,
        double LeftChromePt,
        double RightChromePt)
    {
        /// <summary>Gets whether a panel measurement actually succeeded.</summary>
        public bool Measured => PanelRightPt > 0;

        /// <summary>
        /// Gets the smallest composition width that still leaves a readable plot, in points.
        /// </summary>
        public double WorkableMinimumWidthPt =>
            PanelRightPt + LeftChromePt + RightChromePt + PlotGeometryResolver.MinimumPlotWidthPt;
    }

    /// <summary>
    /// Measures the panel once and derives the plot width, the live plot height and the
    /// inputs a width change needs to recompute both without a second host call.
    /// </summary>
    /// <param name="hidden">The hidden set the measurement must honour.</param>
    /// <returns>The measurement; <see cref="PlotMeasurement.Measured"/> is false when none.</returns>
    /// <remarks>
    /// The width uses the SAME subtraction <see cref="PlotGeometryResolver.MeasurePlotWidth"/>
    /// performs, read through that authority so the displayed figure and the rendered plot
    /// cannot drift. The height is the measured body height the resolver's live plot uses.
    /// </remarks>
    private PlotMeasurement MeasurePlot(IReadOnlySet<string> hidden)
    {
        SizePreset? preset = _state.Preset;
        if (preset is null)
        {
            return default;
        }

        IPanelGridMeasurementPort? port = _panelGridMeasurementPort;
        if (port is null)
        {
            return default;
        }

#pragma warning disable CA1031
        try
        {
            // ADR-0078 D4: the boxes describe the active chart, so the measurement of its panel
            // must be that chart's table, not the workbook's first one. With a locator wired and
            // no chart on the active sheet there is no correct target, so the refusal is recorded
            // and the readout keeps its previous value instead of reporting the first chart's
            // panel (plan §15.5 C7).
            if (!TryGetChartTarget(out GanttChartRef? activeChart))
            {
                RecordMeasureRefusal("NoActiveChart");
                return default;
            }

            PanelGridOutcome outcome = port.Measure(MeasuredColumns(hidden), null, activeChart);
            if (!outcome.Succeeded || outcome.Grid is null)
            {
                RecordMeasureRefusal(outcome.Refusal?.ToString() ?? "none");
                return default;
            }

            PanelCellGrid grid = outcome.Grid;
            double marginPt = _state.IsCustomSize
                ? 0
                : GanttPlotMargins.MarginPt(_state.Margin, _state.MarginCm);
            // Same chrome split the Refresh pipeline uses: the plot starts the measured
            // inset inside the anchor column (GanttSheetLayout.LivePlotOriginInsetPt, so
            // its shapes anchor in a visible column), so the R5.2 margin (twice) plus the
            // frame's outer padding rides on the right. Reading the SAME three numbers the
            // factory passes is what keeps the displayed width the width that is rendered.
            double chrome = GanttCatalogues.MetricDefault(_outerPaddingToken);
            double leftChrome = GanttSheetLayout.LivePlotOriginInsetPt;
            double rightChrome = (marginPt * 2) + chrome;
            return new PlotMeasurement(
                PlotGeometryResolver.MeasurePlotWidth(
                    preset,
                    grid.PanelRightPt,
                    leftChromePt: leftChrome,
                    rightChromePt: rightChrome),
                grid.TotalRowHeightPt > 0 ? grid.TotalRowHeightPt : null,
                grid.PanelRightPt,
                leftChrome,
                rightChrome);
        }
        catch (Exception exception)
        {
            RecordMeasureRefusal(exception.GetType().Name);
            return default;
        }
#pragma warning restore CA1031
    }

    /// <summary>
    /// Records one refused panel measurement, with the chart it was taken for.
    /// </summary>
    /// <param name="reason">The typed refusal, or the exception type that replaced it.</param>
    /// <remarks>
    /// A refused measurement is merged into the snapshot as "keep the previous value", so the stale
    /// width it leaves behind is indistinguishable from a fresh one — the owner's "cannot measure the
    /// width" left no trace at all (plan §12.4). One record per refusal is enough to tell a refused
    /// probe from a successful one that happened to return the same number. Never throws: it runs
    /// inside a ribbon callback, and the sink degrades internally.
    /// </remarks>
    private void RecordMeasureRefusal(string reason) =>
        _commandBoundary?.WriteTechnicalRecord(
            string.Create(
                CultureInfo.InvariantCulture,
                $"gantt.ribbon measure refused={reason} chart={ActiveChart()?.Id.Value ?? "none"} columns={MeasuredColumns(_hiddenColumns).Count}"));

    /// <summary>
    /// Applies one measurement to the snapshot, keeping previously known values when this
    /// measurement produced none.
    /// </summary>
    /// <param name="state">The snapshot to update.</param>
    /// <param name="measurement">The measurement to apply.</param>
    /// <returns>The updated snapshot.</returns>
    /// <remarks>
    /// A refusal (no writer, no host, a transient COM failure) reports no height and no
    /// width. Overwriting with null would blank a good readout and forget the height mirror,
    /// so the merge keeps the last known value instead.
    /// </remarks>
    private static RibbonState WithMeasurement(RibbonState state, PlotMeasurement measurement) =>
        state with
        {
            PlotWidthPt = measurement.WidthPt ?? state.PlotWidthPt,
            PlotHeightPt = measurement.HeightPt ?? state.PlotHeightPt,
            SizeHeightCm = measurement.HeightPt is { } heightPt && heightPt > 0
                ? heightPt / (10.0 * SizePresets.PointsPerMillimetre)
                : state.SizeHeightCm,
        };

    /// <summary>
    /// The display names of the visible table columns, in panel order, for one hidden set.
    /// </summary>
    /// <param name="hidden">The user's hidden set; an empty set measures every visible column.</param>
    /// <returns>The columns the live measurement port measures.</returns>
    /// <remarks>
    /// <see cref="GanttColumnVisibility.VisibleColumns"/> is the single authority, so a
    /// hidden column is never measured (R4.8A D5: a hidden column reports width 0 and the
    /// grid refuses it) and an all-hidden set measures nothing (ADR-0065 D4).
    /// </remarks>
    private static List<string> MeasuredColumns(IReadOnlySet<string> hidden) =>
        [.. GanttColumnVisibility.VisibleColumns(hidden)];

    /// <summary>The two plot-date rows, so one invalidation helper serves both ends.</summary>
    private enum PlotDateRow
    {
        /// <summary>The Start row: edit box, calendar button and Auto checkbox.</summary>
        Start,

        /// <summary>The Finish row: edit box, calendar button and Auto checkbox.</summary>
        Finish,
    }

    /// <summary>
    /// Re-invalidates one plot-date row by control id (R5.1a).
    /// </summary>
    /// <param name="row">The row to repaint.</param>
    /// <remarks>
    /// Three targeted invalidations instead of a blanket
    /// <see cref="Invalidate"/>: that call re-queries every getter on the tab to
    /// repaint three controls. The row is invalidated on the accepted path, so
    /// the committed text appears at once, and on every refused path, so a
    /// rejected entry is replaced by the value that was actually kept.
    /// </remarks>
    private void InvalidatePlotDateRow(PlotDateRow row)
    {
        bool start = row == PlotDateRow.Start;
        InvalidateControl(start ? RibbonControlIds.PlotStartDate : RibbonControlIds.PlotFinishDate);
        InvalidateControl(start ? RibbonControlIds.PlotStartCalendar : RibbonControlIds.PlotFinishCalendar);
        InvalidateControl(start ? RibbonControlIds.PlotStartAuto : RibbonControlIds.PlotFinishAuto);
    }

    /// <summary>
    /// Persists the four plot-range keys through the injected catalogue writer
    /// and schedules the coalesced pass on success.
    /// </summary>
    /// <returns>
    /// <see langword="true"/> when the in-memory state may stand — either the
    /// write succeeded or there is no writer to refuse it; <see langword="false"/>
    /// when the caller must restore the row it was about to commit.
    /// </returns>
    /// <remarks>
    /// <para>
    /// R5.1a V2: only the four plot keys are sent. The writer merges supplied
    /// keys over the table's current values, so a plot commit can no longer
    /// overwrite a newer workbook margin, scale or preset with stale session
    /// state. The payload size costs nothing either way, because the writer
    /// rewrites the whole settings table from the catalogue key set.
    /// </para>
    /// <para>
    /// R5.1a V3: a refusal is an expected outcome, not an exception. The caller
    /// restores the row and the user gets one actionable message, so the box
    /// never shows a date the workbook does not hold.
    /// </para>
    /// <para>
    /// The stored explicit dates persist even while their end is AUTO, so they
    /// survive the round trip and are restored on return to explicit; the
    /// Refresh pipeline still treats an AUTO end as data-derived and ignores its
    /// date text, so persisting it cannot blend the modes.
    /// </para>
    /// </remarks>
    private bool TryPersistPlotRange()
    {
        string startMode = _state.PlotStartAuto ? nameof(PlotRangeMode.DataRange) : nameof(PlotRangeMode.Explicit);
        string finishMode = _state.PlotFinishAuto ? nameof(PlotRangeMode.DataRange) : nameof(PlotRangeMode.Explicit);

        // Validate before persisting so invalid settings never reach the workbook.
        try
        {
            PlotRangeResolver.ValidateSettings(new PlotRangeSettings
            {
                StartMode = startMode,
                FinishMode = finishMode,
                StartDate = _state.PlotStartDate,
                FinishDate = _state.PlotFinishDate,
            });
        }
        catch (ArgumentException exception)
        {
            // A hand-edited workbook can hold Explicit mode with no date. Report
            // it as the row's own warning instead of letting the command
            // boundary translate it into an operation-id error dialog.
            PresentWarning($"{exception.Message} The previous value has been kept.");
            return false;
        }

        return TryWriteSettings(new Dictionary<string, string>(StringComparer.Ordinal)
        {
            ["PlotStartMode"] = startMode,
            ["PlotFinishMode"] = finishMode,
            ["PlotStartDate"] = _state.PlotStartDate,
            ["PlotFinishDate"] = _state.PlotFinishDate,
        });
    }

    /// <summary>
    /// Persists the five R5.2 layout keys through the injected catalogue writer.
    /// </summary>
    /// <returns>Whether the in-memory state may stand.</returns>
    /// <remarks>
    /// Kept apart from <see cref="TryPersistPlotRange"/> so a layout edit writes
    /// only the layout keys and a date edit writes only the dates: each commit
    /// leaves the other group's workbook values untouched.
    /// </remarks>
    private bool TryPersistPlotLayout() =>
        TryWriteSettings(new Dictionary<string, string>(StringComparer.Ordinal)
        {
            ["TimeScale"] = _state.TimeScale.ToString(),
            // The month band carries two label forms (MM and MMM), so the
            // format is the user's stored selection rather than a derivation
            // of the scale. The pair is kept compatible by the setter and by
            // the load path (both normalise through
            // GanttChartSettings.IsCompatible), so persisting the selection
            // cannot write a pair the catalogue reader refuses.
            ["PeriodLabelFormat"] = _state.PeriodLabelFormat.ToString(),
            ["Margin"] = _state.Margin.ToString(),
            ["MarginCm"] = _state.MarginCm.ToString("R", CultureInfo.InvariantCulture),
            ["SizePreset"] = _state.Preset?.Key ?? SizePresets.Default.Key,
            ["SizeWidthCm"] = _state.SizeWidthCm.ToString("R", CultureInfo.InvariantCulture),
            ["SizeHeightCm"] = _state.SizeHeightCm.ToString("R", CultureInfo.InvariantCulture),
        });

    /// <summary>
    /// Writes one key set and schedules the coalesced automatic pass on success.
    /// </summary>
    /// <param name="values">The keys to write.</param>
    /// <param name="failureMessage">
    /// The sentence shown when the write is refused, so a duration or calendar refusal does
    /// not claim the plot settings failed.
    /// </param>
    /// <returns>Whether the in-memory state may stand.</returns>
    private bool TryWriteSettings(
        Dictionary<string, string> values,
        string failureMessage = "The plot settings could not be saved.")
    {
        IConfigCatalogueWriter? writer = _catalogueWriter;
        if (writer is null)
        {
            // No workbook wiring (a headless test, or no initialised sheet): the
            // in-memory state is the whole truth and there is nothing to refuse.
            // Record it so a half-armed session is diagnosable instead of
            // silently not persisting and not scheduling a refresh.
            _commandBoundary.WriteTechnicalRecord("gantt.settings persist skipped=no-writer");
            return true;
        }

        ConfigWriteOutcome outcome;
        // CA1031: this runs from a ribbon callback, where an escaping exception
        // surfaces as a host error dialog. A write failure is a refusal: the row
        // is restored and the user is told, exactly as for a typed refusal.
#pragma warning disable CA1031
        try
        {
            outcome = WriteSettingsForActiveChart(writer, values);
        }
        catch (Exception exception)
        {
            _commandBoundary.WriteTechnicalRecord(
                $"gantt.settings persist threw keys={values.Count} type={exception.GetType().FullName}");
            PresentWarning("The plot settings could not be saved. The previous value has been kept.");
            return false;
        }
#pragma warning restore CA1031

        if (outcome.Succeeded)
        {
            ScheduleAutomaticRefresh();
            return true;
        }

        _commandBoundary.WriteTechnicalRecord(
            string.Create(
                CultureInfo.InvariantCulture,
                $"gantt.settings persist refused keys={values.Count} reason={outcome.Refusal}"));
        PresentWarning(
            $"{failureMessage} ({outcome.Refusal}) The previous value has been kept.");
        return false;
    }

    /// <summary>
    /// Writes one key set to the chart the ribbon is showing.
    /// </summary>
    /// <param name="writer">The catalogue writer to use.</param>
    /// <param name="values">The keys to write.</param>
    /// <returns>The typed outcome. On a refusal nothing was mutated.</returns>
    /// <remarks>
    /// <para>
    /// ADR-0078 D5: a chart-presentation key on a duplicated chart is that chart's override, so
    /// the write goes to <c>tblGanttChartSettings</c> and the first chart's global rows keep their
    /// values. The default chart — and every session with no resolved chart — keeps writing the
    /// global rows, so a one-chart workbook is byte-identical.
    /// </para>
    /// <para>
    /// <see cref="GanttWorkbookSettings.WorkbookGlobalKeys"/> are user preferences, not chart
    /// presentation (owner default 2026-11-28), so they stay in the global rows whichever chart
    /// is active. No current caller mixes the two classes in one payload; if one ever does, the
    /// global rows are written first and the chart override second.
    /// </para>
    /// </remarks>
    private ConfigWriteOutcome WriteSettingsForActiveChart(
        IConfigCatalogueWriter writer,
        IReadOnlyDictionary<string, string> values)
    {
        GanttChartRef? chart = ActiveChart();
        if (chart is not { } resolved || resolved.Id.IsDefault)
        {
            return writer.WriteSettings(values);
        }

        Dictionary<string, string> global = new(StringComparer.Ordinal);
        Dictionary<string, string?> overrides = new(StringComparer.Ordinal);
        foreach (KeyValuePair<string, string> entry in values)
        {
            if (GanttWorkbookSettings.IsWorkbookGlobal(entry.Key))
            {
                global[entry.Key] = entry.Value;
            }
            else
            {
                overrides[entry.Key] = entry.Value;
            }
        }

        bool wroteGlobal = false;
        if (global.Count > 0)
        {
            ConfigWriteOutcome globalOutcome = writer.WriteSettings(global);
            if (!globalOutcome.Succeeded)
            {
                return globalOutcome;
            }

            wroteGlobal = true;
        }

        return overrides.Count == 0
            ? (wroteGlobal ? ConfigWriteOutcome.Ok() : ConfigWriteOutcome.OkWithoutChanges())
            : writer.WriteChartSettings(resolved.Id, overrides);
    }

    /// <summary>
    /// Opens the theme settings dialog, applies edits through the catalogue
    /// writer, and returns whether themed edits were written. Never throws.
    /// </summary>
    internal bool ShowThemeSettingsDialog()
    {
        if (_catalogueReader is null || _catalogueWriter is null)
        {
            return false;
        }

        // CA1031: the dialog runs on the Excel main STA thread (the Ribbon
        // onAction thread). Any failure must not propagate into Excel.
#pragma warning disable CA1031
        try
        {
            // Read current themed values from the workbook
            ConfigReadOutcome outcome = _catalogueReader.Read();
            if (!outcome.Succeeded)
            {
                return false;
            }

            ThemeEditRequest request = ThemeEditRequestFactory.FromWorkbook(outcome);

            // Show the WinForms dialog. Virtual so tests can substitute a
            // non-blocking dialog result instead of running a message loop.
            //
            // The write is INJECTED into the dialog (R5.6 WI-C) rather than
            // performed here after it closes. The contrast warning has to be
            // shown while the dialog is still open -- a warning the user
            // never sees is not a warning -- and the writer lives in this
            // service, so the dialog calls back through it. The dialog
            // applies the write BEFORE it surfaces the warning, so the
            // warning stays advisory and never blocks the write.
            bool writeRefused = false;
            using ThemeSettingsForm dialog = new ThemeSettingsForm(
                request,
                validated =>
                {
                    ConfigWriteOutcome? writeOutcome = _catalogueWriter.WriteTheme(validated);
                    if (writeOutcome is { Succeeded: true })
                    {
                        ScheduleAutomaticRefresh();
                        return true;
                    }

                    if (writeOutcome is not null)
                    {
                        writeRefused = true;
                        _errorPresenter(
                            $"Failed to write theme settings: {writeOutcome.Refusal}");
                    }

                    return false;
                });
            if (ShowThemeSettingsDialog(dialog) == DialogResult.OK)
            {
                ThemeEditRequest? validated = dialog.GetValidatedRequest();
                if (validated != null)
                {
                    // The dialog already performed the write. A dialog built
                    // without a writer -- which is how the unit tests drive it
                    // -- leaves the write to this method, so the write happens
                    // here in that case and NOT twice.
                    if (dialog.WroteRequest)
                    {
                        return !writeRefused;
                    }

                    ConfigWriteOutcome? writeOutcome = _catalogueWriter.WriteTheme(validated);
                    if (writeOutcome is not null && writeOutcome.Succeeded)
                    {
                        ScheduleAutomaticRefresh();
                        return true;
                    }
                    else if (writeOutcome is not null)
                    {
                        _errorPresenter(
                            $"Failed to write theme settings: {writeOutcome.Refusal}");
                    }
                }
            }
        }
        catch
        {
            // Intentionally empty: a dialog failure must not escape into Excel.
        }
#pragma warning restore CA1031

        return false;
    }

    /// <summary>
    /// Shows the theme settings dialog modally and returns the user's result.
    /// Virtual so tests can substitute a non-blocking dialog result instead of
    /// running a WinForms message loop, which would block forever without a
    /// user to click OK or Cancel.
    /// </summary>
    protected virtual DialogResult ShowThemeSettingsDialog(ThemeSettingsForm dialog) => dialog.ShowDialog();

    /// <summary>
    /// Opens the chart-title dialog, applies edits through the catalogue
    /// writer, and returns whether title edits were written. Never throws.
    /// </summary>
    internal bool ShowChartTitleDialog()
    {
        if (_catalogueReader is null || _catalogueWriter is null)
        {
            return false;
        }

        // CA1031: the dialog runs on the Excel main STA thread (the Ribbon
        // onAction thread). Any failure must not propagate into Excel.
#pragma warning disable CA1031
        try
        {
            // Read current values from the workbook so the dialog shows the
            // user's actual title, not the code-owned default.
            ConfigReadOutcome outcome = _catalogueReader.Read();
            if (!outcome.Succeeded)
            {
                return false;
            }

            // ADR-0078 D7: the dialog must show the ACTIVE chart's effective title, so a
            // duplicated chart is not pre-filled from the first chart's global row.
            GanttChartRef? activeChart = ActiveChart();
            IReadOnlyDictionary<string, string> settings = activeChart is null
                ? outcome.Settings
                : outcome.SettingsFor(activeChart.Id);
            string currentTitle = settings.TryGetValue("ChartTitle", out string? title)
                ? title
                : GanttCatalogues.SettingDefault("ChartTitle") ?? GanttWorkbookContract.DefaultChartTitle;
            bool currentShow = !settings.TryGetValue("ShowTitle", out string? showText)
                || !string.Equals(showText, "FALSE", StringComparison.Ordinal);

            // Show the WinForms dialog
            using ChartTitleForm dialog = new ChartTitleForm(currentTitle, currentShow);
            if (dialog.ShowDialog() == DialogResult.OK)
            {
                ChartTitleEditRequest? validated = dialog.GetValidatedRequest();
                if (validated != null)
                {
                    // Write exactly the two intended settings rows, to the active chart.
                    ConfigWriteOutcome? writeOutcome = WriteSettingsForActiveChart(
                        _catalogueWriter,
                        ChartTitleEditRequest.ToSettings(validated));
                    if (writeOutcome is not null && writeOutcome.Succeeded)
                    {
                        ScheduleAutomaticRefresh();
                        return true;
                    }
                    else if (writeOutcome is not null)
                    {
                        _errorPresenter(
                            $"Failed to write chart title: {writeOutcome.Refusal}");
                    }
                }
            }
        }
        catch
        {
            // Intentionally empty: a dialog failure must not escape into Excel.
        }
#pragma warning restore CA1031

        return false;
    }

    /// <summary>
    /// Loads the four plot-range settings from the active workbook into the
    /// current state snapshot. Uses the injected IConfigCatalogueReader to read
    /// the settings table. A refused or failed read keeps the in-memory state
    /// untouched (fix for the stuck checkbox: the post-click refresh must not
    /// overwrite a just-set mode with stale snapshot data when the workbook
    /// cannot be read mid-click). A successful read adopts the workbook's
    /// modes and explicit dates, normalising any parseable explicit date
    /// (bare Excel serials from pre-fix workbooks, unpadded input) to
    /// dd-MMM-yy so the edit box never shows a raw number; an unparsable
    /// stored date is kept verbatim so the failure stays visible instead of
    /// being silently replaced. Then derives the effective display dates so
    /// disabled AUTO edit boxes show the current data range date.
    /// Mode text parses through the single PlotRangeModes authority, so the
    /// display and the Refresh pipeline cannot disagree on what AUTO means.
    /// Never throws.
    /// </summary>
    /// <summary>
    /// Adopts the workbook's persisted automatic-refresh switch into the session (R5.20).
    /// </summary>
    /// <param name="settings">The settings map the activation read produced.</param>
    /// <remarks>
    /// The parse belongs to <see cref="GanttAutoRefresh.Parse"/> so an absent or unreadable row
    /// means enabled, exactly as it did before the key existed. This runs only on the two occasions
    /// the workbook is authoritative — first load and a workbook change — because re-seeding on
    /// every Refresh would undo a switch the user had just pressed whose persist Excel refused.
    /// </remarks>
    internal static void SeedPersistedSwitches(IReadOnlyDictionary<string, string> settings)
    {
        ArgumentNullException.ThrowIfNull(settings);

        AutoRefreshPreferences.Shared.ApplyStored(
            settings.TryGetValue(GanttAutoRefresh.SettingKey, out string? stored) ? stored : null);

        // R8.8: the same activation read seeds the PNG-export target and remembered folder.
        PngExportPreferences.Shared.ApplyStored(settings);
    }

    private void LoadPlotSettingsFromWorkbook()
    {
        // R5.26 D4: a refused or skipped read is not evidence that the sheet should be adopted, so
        // the marker is cleared first and set only by a successful read below.
        _activeChartProtectsGanttSheet = null;

        if (_catalogueReader is null)
        {
            return;
        }

        // CA1031: the capture runs inside Ribbon callbacks and Excel events; a
        // source failure keeps the last known snapshot instead of propagating
        // into Excel.
#pragma warning disable CA1031
        try
        {
            ConfigReadOutcome outcome = _catalogueReader.Read();
            if (outcome.Succeeded && outcome.Settings is not null)
            {
                // ADR-0078 D7: the boxes describe the chart on the active sheet, so a per-chart
                // override wins and every other key falls back to the global rows. With no
                // locator, or no active chart, the global map is used exactly as before.
                GanttChartRef? activeChart = ActiveChart();
                IReadOnlyDictionary<string, string> settings = activeChart is null
                    ? outcome.Settings
                    : outcome.SettingsFor(activeChart.Id);

                // R5.26 D4/D10: the one read caches the marker the reconcile consumes. The parse is
                // Core's single ProtectGanttSheet authority, so the refresh path and the open path
                // cannot disagree about what the stored text means.
                _activeChartProtectsGanttSheet = GanttProtectionSwitch.Protects(settings);

                string startMode = settings.TryGetValue("PlotStartMode", out string? startModeVal) ? startModeVal : string.Empty;
                string finishMode = settings.TryGetValue("PlotFinishMode", out string? finishModeVal) ? finishModeVal : string.Empty;
                string startDate = PlotRangeProjection.NormaliseStoredPlotDate(
                    settings.TryGetValue("PlotStartDate", out string? startDateVal) ? startDateVal : string.Empty);
                string finishDate = PlotRangeProjection.NormaliseStoredPlotDate(
                    settings.TryGetValue("PlotFinishDate", out string? finishDateVal) ? finishDateVal : string.Empty);

                bool startAuto = PlotRangeModes.TryParse(startMode, out PlotRangeMode parsedStart)
                    && parsedStart == PlotRangeMode.DataRange;
                bool finishAuto = PlotRangeModes.TryParse(finishMode, out PlotRangeMode parsedFinish)
                    && parsedFinish == PlotRangeMode.DataRange;

                // R5.2 layout settings. Each is parsed through its closed Core
                // authority and falls back to the catalogue default on an
                // absent or unknown stored value, so a workbook that never set
                // a scale renders identically to a freshly initialised one.
                GanttTimeScale timeScale = PlotRangeProjection.ReadTimeScale(settings);
                GanttPlotMargin margin = PlotRangeProjection.ReadMargin(settings);
                double marginCm = PlotRangeProjection.ReadMarginCm(settings);
                SizePreset? preset = PlotRangeProjection.ReadPreset(settings);
                GanttPeriodLabelFormat periodLabelFormat =
                    PlotRangeProjection.ReadPeriodLabelFormat(settings, timeScale);
                double sizeWidthCm = PlotRangeProjection.ReadSizeWidthCm(settings);
                double sizeHeightCm = PlotRangeProjection.ReadSizeHeightCm(settings);

                // The dropdown's ticks and the width display must read the SAME hidden set.
                // This was below the assignment, so PlotWidthPt was measured from the previous
                // activation's set (ADR-0065 D5).
                LoadColumnVisibilityFromWorksheet();

                // R5.25: the duration mode is chart presentation and follows the same
                // overlay as the scale, so a duplicated chart's own value wins and an
                // absent key reads as calendar days.
                GanttDurationMode durationMode = GanttDurationModes.TryParse(
                    settings.TryGetValue(GanttDurationModes.SettingKey, out string? modeText) ? modeText : null,
                    out GanttDurationMode parsedMode)
                    ? parsedMode
                    : GanttDurationModes.Default;

                _state = _state with
                {
                    PlotStartAuto = startAuto,
                    PlotFinishAuto = finishAuto,
                    PlotStartDate = startDate,
                    PlotFinishDate = finishDate,
                    TimeScale = timeScale,
                    PeriodLabelFormat = periodLabelFormat,
                    DurationMode = durationMode,
                    Margin = margin,
                    MarginCm = marginCm,
                    Preset = preset,
                    IsCustomSize = SizePresets.IsCustom(preset),
                    SizeWidthCm = sizeWidthCm,
                    SizeHeightCm = sizeHeightCm,
                };
                // D10/D11: one measurement keeps the live width and height readouts current
                // for presets too — a wider table shrinks the plot inside the same page —
                // and refreshes the SizeHeightCm mirror.
                _state = WithMeasurement(_state, MeasurePlot(_hiddenColumns));

                RefreshEffectivePlotDates(settings);

                // R5.20: the persisted automatic-refresh switch rides the same read on the two
                // occasions the workbook is authoritative (first load, workbook change) and is
                // left alone on every other Refresh. No second catalogue read is spent on it.
                if (_seedPersistedSwitches)
                {
                    SeedPersistedSwitches(settings);
                    _seedPersistedSwitches = false;
                }
            }
        }
        catch
        {
            // Degrade gracefully: the in-memory state is still correct,
            // and the next refresh re-reads the worksheet.
        }
#pragma warning restore CA1031
    }

    /// <summary>
    /// The caller's current day, as an injectable seam.
    /// </summary>
    /// <returns>The host's current date.</returns>
    /// <remarks>
    /// Core never reads a clock, so the ribbon supplies the day the plot-range resolver
    /// anchors its empty-table fallback to. Virtual so a test can pin the default range
    /// instead of depending on the machine's date.
    /// </remarks>
    internal virtual DateOnly Today() => DateOnly.FromDateTime(DateTime.Today);

    /// <summary>
    /// Derives the effective display dates for both edit boxes (fix plan
    /// ruling 1): the explicit date in explicit mode, the TRUE chart plot
    /// bound in automatic mode (the month-snapped extent Refresh renders, not
    /// the raw padded data extent), or empty when neither is known. Uses the
    /// same ingredients Refresh consumes (table rows, row validation, the
    /// plot resolver, then the per-end padding-then-snap), so the disabled
    /// AUTO box shows exactly what Refresh would render. A failed derivation
    /// keeps the last known display value rather than blanking the box.
    /// Never throws.
    /// </summary>
    /// <param name="settings">The effective settings map just loaded from the workbook.</param>
    private void RefreshEffectivePlotDates(IReadOnlyDictionary<string, string> settings)
    {
        (string start, string finish) = PlotRangeProjection.ResolveEffectiveDates(
            _state,
            settings,
            () => ActiveTableReader()?.Read(),
            Today());

        _state = _state with
        {
            EffectivePlotStartDate = start,
            EffectivePlotFinishDate = finish,
        };
    }

    /// <summary>
    /// Arms the service for this session: subscribes the workbook-state events,
    /// loads plot settings from the active workbook, and performs the first
    /// refresh. Called once by <see cref="AddInHost"/> after the host sources
    /// are wired. Never throws.
    /// </summary>
    internal void Activate()
    {
        // Adopt the host's application object, but ONLY when no adapter is
        // present. The application object may be unavailable during
        // AddInHost.AutoOpen (Excel-DNA has not finished initialising) and
        // available by the time the ribbon onLoad or the queued fallback fires;
        // AddInHost therefore injects no adapter in that case, and this re-probe
        // supplies the late-arriving one.
        //
        // An adapter that IS present is authoritative. Re-probing
        // unconditionally used to replace it, which was wrong twice over: on the
        // live path it discarded an adapter the host had deliberately injected,
        // and in a test process running alongside Excel it replaced the test
        // fake with a real adapter over the *developer's open workbook*, making
        // the AddIn suite pass or fail depending on whether Excel happened to be
        // running on the machine.
        if (_applicationAdapter is null)
        {
            object? application = ResolveHostApplication();
            if (application is not null)
            {
                SetApplicationAdapter(new ExcelApplicationAdapter(application));
            }
        }

        // One wiring object per activation: it owns this session's four connections and the
        // scheduler, and replaces any previous set so a second load cannot double-subscribe.
        _eventWiring?.DetachAll();
        _eventWiring = new RibbonEventWiring(
            _applicationAdapter,
            _selectionIdentifier,
            OnSelectionChanged,
            OnSheetActivated,
            OnWorkbookStateChanged,
            OnWorkbookActivated);
        _eventWiring.Subscribe();
        LoadPlotSettingsFromWorkbook();

        // Deliberately NO outline-symbol repair here. Activate runs on every add-in load,
        // including in the AddIn test host, where ExcelDnaUtil.Application resolves the
        // developer's LIVE Excel; a repair call from here reached that instance and wrote
        // a `gantt.protection protect outlining` record into the AutoOpen fixtures,
        // turning 9 AddInHostTests red. The reopen case is covered where it is safe: the
        // workbook-state handler repairs before its refresh (3ef5507), and a chart refresh
        // re-applies the option through the protect cycle (5a44c4d).
        Refresh();

        // R5.26 D3/D5: a cold start may load into an already-open workbook, where the activation
        // event was delivered before this subscription existed. The reconciler is injected, so this
        // is inert until the host wires the live one and a test can never touch live Excel.
        ReconcileProtection();
    }

    /// <summary>
    /// Resolves the live Excel application object for
    /// <see cref="Activate"/>'s late re-probe. A seam, not a direct call,
    /// because <c>ExcelDnaUtil.Application</c> resolves the *running* Excel
    /// instance even from a process that never loaded the add-in: a test that
    /// asserted on the production probe's result would silently depend on
    /// whether Excel was open on the machine.
    /// </summary>
    /// <returns>The live application object, or null when the host supplied none.</returns>
    internal virtual object? ResolveHostApplication() => ExcelDna.Integration.ExcelDnaUtil.Application;

    /// <summary>
    /// Whether **Undo paste** has anything to undo on the chart the user is looking at.
    /// </summary>
    /// <remarks>
    /// The active chart is read here, not in the session, so a sheet switch re-evaluates the answer
    /// on the invalidation <see cref="Refresh"/> already performs: a chart with nothing armed
    /// disables the button instead of leaving it live until the command refuses.
    /// </remarks>
    /// <returns><see langword="true"/> when the armed ids belong to the active chart.</returns>
    internal bool IsPasteUndoAvailable() => PasteUndoSession.Current.IsAvailableFor(ActiveChart());

    /// <summary>
    /// Captures a fresh snapshot from the injected sources and invalidates the Ribbon.
    /// </summary>
    /// <param name="reloadSettings">
    /// Whether to re-read the workbook's plot settings first. The activation handler passes
    /// <see langword="false"/> after its own read (R5.26 D4/D9), so one activation spends one read.
    /// Every pre-existing caller keeps the re-reading behaviour.
    /// </param>
    internal void Refresh(bool reloadSettings = true)
    {
        if (reloadSettings)
        {
            LoadPlotSettingsFromWorkbook();
        }

        _state = CaptureSnapshot(_state, ReadSnapshotFacts());

        // Re-measure on every refresh so the plot width and height displays are the live
        // numbers whatever the size mode is (R8.9 D10). A refusal keeps the previous value.
        _state = WithMeasurement(_state, MeasurePlot(_hiddenColumns));

        Invalidate();

        // Owner ruling D-4: every chart refresh restores the add-in tab, so a
        // refresh cannot leave the user looking at the Table Design tab.
        ActivateGanttTab();
    }

    /// <summary>
    /// Republishes the snapshot after a table change, without reloading the plot settings
    /// and without re-deriving the plot range. Never throws.
    /// </summary>
    /// <param name="plotStart">
    /// The inclusive plot start the pass rendered, or null when unknown or when the
    /// projection is not driven by a pass.
    /// </param>
    /// <param name="plotFinish">
    /// The inclusive plot finish the pass rendered, or null when unknown or when the
    /// projection is not driven by a pass.
    /// </param>
    /// <param name="measurePlot">
    /// Whether to re-read the hidden-column set and re-measure the plot. The explicit
    /// Refresh did both through <see cref="Refresh"/> and keeps them; the automatic and
    /// suspended paths never did.
    /// </param>
    /// <remarks>
    /// <para>
    /// <b>This is the ribbon's projection of the table, not of the render.</b> The
    /// scheduled pass and the scheduler's suspended path both call it, so the cell-aware
    /// controls follow the sheet whether or not a chart is rebuilt (owner ruling
    /// 2026-11-27).
    /// </para>
    /// <para>
    /// <b>No plot-settings reload.</b> <see cref="LoadPlotSettingsFromWorkbook"/> re-derives
    /// the AUTO dates from its own table read, which is the second derivation the refresh
    /// outcome's plot fields exist to prevent; the caller supplies the range the pass
    /// actually used.
    /// </para>
    /// </remarks>
    internal void RefreshAfterTableChange(
        DateOnly? plotStart = null,
        DateOnly? plotFinish = null,
        bool measurePlot = false)
    {
        _state = CaptureSnapshot(_state, ReadSnapshotFacts());

        if (measurePlot)
        {
            // The explicit Refresh re-asks the sheet the same two questions the full
            // Refresh asks, so a manually unhidden managed column and a live geometry
            // change are both reflected. The automatic and suspended paths never measured.
            LoadColumnVisibilityFromWorksheet();
            _state = WithMeasurement(_state, MeasurePlot(_hiddenColumns));
        }

        UpdateEffectivePlotDates(plotStart, plotFinish);
        Invalidate();
    }

    /// <summary>
    /// Reads the workbook facts one snapshot needs and refreshes the cached rows the
    /// row-action context reads. Never throws.
    /// </summary>
    /// <returns>
    /// The freshly probed facts. A failed read leaves every fact null, which keeps the
    /// published value (the sticky-snapshot policy).
    /// </returns>
    private SnapshotProbeFacts ReadSnapshotFacts()
    {
        // Probe the workbook facts the mode and the data-gated controls need (R5.16).
        // Succeeded is the sheet-initialised fact: the previous `refusal != TableMissing`
        // test counted a workbook-less host as initialised. ConfigurationPresent
        // separates a first run from a damaged workbook that needs repair. Every value
        // stays nullable so a transient probe failure keeps the last known values instead
        // of flipping the ribbon to FirstRun.
        bool? sheetInitialised = null;
        bool? configurationPresent = null;
        bool? ganttSheetPresent = null;
        bool? criticalIntervalParentAvailable = null;
        bool? activeSheetIsGanttSheet = null;
        bool? hasGroups = null;
        if (ActiveTableReader() is { } activeReader)
        {
#pragma warning disable CA1031
            try
            {
                GanttTableReadOutcome tableOutcome = activeReader.Read();
                sheetInitialised = tableOutcome.Succeeded;
                configurationPresent = tableOutcome.ConfigurationPresent;
                ganttSheetPresent = tableOutcome.GanttSheetPresent;
                activeSheetIsGanttSheet = tableOutcome.ActiveSheetIsGanttSheet;
                criticalIntervalParentAvailable =
                    tableOutcome.Succeeded && RibbonSnapshotFactory.HasEligibleParent(tableOutcome.Rows);
                if (tableOutcome.Succeeded)
                {
                    _lastTableRows = tableOutcome.Rows;
                    hasGroups = tableOutcome.Rows.Any(row => !string.IsNullOrEmpty(row.ParentId));
                }
            }
            catch
            {
                // Keep the previous values: a transient COM failure must
                // not grey the controls (same policy as the source probes).
            }
#pragma warning restore CA1031
        }

        // Plan §16.10 C7b: the locator owns "is the active sheet a chart sheet", so the read no
        // longer has to answer it. In a live session the locator is always wired, and a locator that
        // names no chart is exactly the user sitting on a sheet that carries none — which is why the
        // read alone cannot be trusted for this gate once the add-in is active.
        if (ProbeActiveSheetIsGanttSheet() is { } fromLocator)
        {
            activeSheetIsGanttSheet = fromLocator;
        }

        return new SnapshotProbeFacts(
            SheetInitialised: sheetInitialised,
            ConfigurationPresent: configurationPresent,
            GanttSheetPresent: ganttSheetPresent,
            CriticalIntervalParentAvailable: criticalIntervalParentAvailable,
            ActiveSheetIsGanttSheet: activeSheetIsGanttSheet,
            HasGroups: hasGroups);
    }

    /// <summary>
    /// Answers "is the active sheet a Gantt chart sheet" from the locator, which owns that question.
    /// </summary>
    /// <returns>
    /// <see langword="true"/> or <see langword="false"/> when a locator is wired, or
    /// <see langword="null"/> when none is, so a session without one keeps the read's answer.
    /// </returns>
    /// <remarks>
    /// Written as its own probe rather than reusing <see cref="ActiveChart"/> so the two callers read
    /// differently: this one asks a yes/no question and treats a locator failure as "not
    /// determinable" (the sticky policy keeps the published value) rather than as "no chart".
    /// </remarks>
    private bool? ProbeActiveSheetIsGanttSheet()
    {
        if (_chartLocator is null)
        {
            return null;
        }

        // CA1031: a locator failure is a host failure, and the probe is nullable precisely so it
        // can report "not determinable" instead of flipping the gate.
#pragma warning disable CA1031
        try
        {
            return _chartLocator.FindActiveChart() is not null;
        }
        catch
        {
            return null;
        }
#pragma warning restore CA1031
    }

    /// <summary>
    /// Refreshes the ribbon after a plot control commit WITHOUT re-reading
    /// the workbook. Retained for contract tests; the setters now invalidate
    /// directly, so the click path no longer calls this. Never throws.
    /// </summary>
    internal void RefreshAfterPlotClick()
    {
        // CA1031: runs inside Ribbon callbacks; any failure degrades to the
        // last known snapshot rather than propagating into Excel.
#pragma warning disable CA1031
        try
        {
            _state = CaptureSnapshot(
                _state,
                new SnapshotProbeFacts(SheetInitialised: _state.SheetInitialised));
            _state = WithMeasurement(_state, MeasurePlot(_hiddenColumns));
            Invalidate();
        }
        catch
        {
            // Degrade gracefully: the in-memory state is still correct.
        }
#pragma warning restore CA1031
    }

    /// <summary>
    /// Gets whether the control with <paramref name="controlId"/> is enabled. Every control is a pure
    /// read of the cached snapshot: no Excel probe, no ribbon call, no log write, and no exception for
    /// any input. Never throws.
    /// </summary>
    /// <param name="controlId">The Ribbon control ID, or null when unprobeable.</param>
    /// <returns>The control's enabled state (fail-open for unknown IDs).</returns>
    /// <remarks>
    /// The two protection toggles are answered here rather than from <see cref="RibbonState"/>'s
    /// snapshot table because their enablement is a ribbon fact rather than a document fact: both are
    /// always available on an initialised sheet, and what varies is the state they report. Asking a
    /// lock button to be "enabled only when there is something to unlock" is what made the previous
    /// shape pair unable to enable itself.
    /// </remarks>
    internal virtual bool GetEnabled(string? controlId) => controlId switch
    {
        // Owner ruling 2026-11-09: the two toggles replace the shape pair. A toggle is always
        // available on an initialised sheet — what varies is the state it reports, not whether it
        // can be pressed. R5.16b adds the active-sheet gate like every other chart command.
        RibbonControlIds.ToggleChartLock
            or RibbonControlIds.ToggleCellLock
            or RibbonControlIds.ToggleAutoRefresh =>
            _state.HasActiveWorkbook && _state.SheetInitialised && _state.ActiveSheetIsGanttSheet,
        _ => _state.IsEnabled(controlId),
    };

    /// <summary>
    /// Records that a refresh completed (R8.8), so the next Export PNG click knows the
    /// chart on the sheet matches the table. Store-only: nothing queries this during a
    /// ribbon refresh, so it costs no invalidation.
    /// </summary>
    internal void MarkChartRenderCurrent() => ChartRenderCurrent = true;

    /// <summary>
    /// Selects the PNG-export target from the pressed menu toggle (R8.8), persists it in the
    /// workbook, and re-queries the two toggles and the main button's label.
    /// </summary>
    /// <param name="controlId">The toggle's control id, or null when unprobeable.</param>
    /// <remarks>
    /// A toggled-off press still selects its own target, so the pair behaves as radio buttons:
    /// clicking the active row never leaves both rows unpressed. A refused persist leaves the
    /// session choice standing; the workbook row is re-written on the next change.
    /// </remarks>
    internal void SetPngExportTarget(string? controlId)
    {
        PngExportTarget target =
            string.Equals(controlId, RibbonControlIds.ExportPngTargetFile, StringComparison.Ordinal)
                ? PngExportTarget.File
                : PngExportTarget.Clipboard;
        PngExportPreferences.Shared.Target = target;

        _ = _catalogueWriter?.WriteSettings(new Dictionary<string, string>(StringComparer.Ordinal)
        {
            [GanttPngExport.TargetSettingKey] = GanttPngExport.Format(target),
        });

        InvalidateControl(RibbonControlIds.ExportPng);
        InvalidateControl(RibbonControlIds.ExportPngTargetClipboard);
        InvalidateControl(RibbonControlIds.ExportPngTargetFile);
    }

    /// <summary>
    /// Records the folder a successful file export wrote to (R8.8 D9): the session snapshot and
    /// the workbook row, so the next save dialog reopens there.
    /// </summary>
    /// <param name="folder">The chosen folder, or null/blank to record nothing.</param>
    internal void PersistPngExportFolder(string? folder)
    {
        if (string.IsNullOrWhiteSpace(folder))
        {
            return;
        }

        PngExportPreferences.Shared.Folder = folder;
        _ = _catalogueWriter?.WriteSettings(new Dictionary<string, string>(StringComparer.Ordinal)
        {
            [GanttPngExport.FolderSettingKey] = folder,
        });
    }

    /// <summary>
    /// Resolves the save dialog's initial folder (R8.8 D9): the remembered folder when it still
    /// exists, else the active workbook's own folder, else null for the host default.
    /// </summary>
    /// <returns>The initial directory, or null.</returns>
    internal string? ResolvePngExportInitialFolder()
    {
        string remembered = PngExportPreferences.Shared.Folder;
        return !string.IsNullOrWhiteSpace(remembered) && Directory.Exists(remembered)
            ? remembered
            : _applicationAdapter?.ActiveWorkbookFolder();
    }

    /// <summary>
    /// Gets whether the Ribbon group with <paramref name="groupId"/> is visible
    /// (R5.16). A pure read of the cached snapshot: no Excel probe, no ribbon
    /// call, and no exception for any input. Never throws.
    /// </summary>
    /// <param name="groupId">The Ribbon group ID, or null when unprobeable.</param>
    /// <returns>The group's visibility (fail-closed: an unknown ID is hidden).</returns>
    internal virtual bool GetVisible(string? groupId) => _state.IsVisible(groupId);

    /// <summary>
    /// Gets whether the CHART toggle is pressed, which is the state the button shows.
    /// </summary>
    /// <param name="control">The Ribbon control, or <see langword="null"/>.</param>
    /// <returns><see langword="true"/> while the chart's shapes are locked.</returns>
    /// <remarks>
    /// Pressed means locked, which is the conventional reading of a toggle and needs no legend. The
    /// value comes from <see cref="ProtectionPreferences"/>, the same object the protection port reads,
    /// so the button cannot disagree with what the sheet actually enforces.
    /// </remarks>
    internal static bool GetToggleChartLockPressed(IRibbonControl? control)
    {
        _ = control;
        return ProtectionPreferences.Shared.ChartLocked;
    }

    /// <summary>
    /// Gets whether the CELL toggle is pressed: <see langword="true"/> while the cells outside the
    /// visible table are read-only.
    /// </summary>
    /// <param name="control">The Ribbon control, or <see langword="null"/>.</param>
    /// <returns><see langword="true"/> while those cells are locked, which is the default.</returns>
    internal static bool GetToggleCellLockPressed(IRibbonControl? control)
    {
        _ = control;
        return !ProtectionPreferences.Shared.CellsUnlocked;
    }

    /// <summary>
    /// The wording the CHART toggle shows for a lock state (R5.18f, owner ruling 2026-11-13).
    /// </summary>
    /// <param name="locked">Whether the chart's shapes are locked.</param>
    /// <returns>The control's label.</returns>
    /// <remarks>
    /// The label states the <em>current state</em> rather than an action, because the control is a
    /// toggle whose pressed state already says what is true; an action label ("Lock chart" while
    /// unlocked) would contradict it. It is a separate function so the wording has one authority and
    /// can be pinned without a host.
    /// </remarks>
    internal static string ChartLockLabel(bool locked) => locked ? "Chart locked" : "Chart unlocked";

    /// <summary>
    /// The wording the CELL toggle shows for a lock state (R5.18f), the parallel of
    /// <see cref="ChartLockLabel"/>.
    /// </summary>
    /// <param name="locked">Whether the cells outside the visible table are locked.</param>
    /// <returns>The control's label.</returns>
    internal static string CellLockLabel(bool locked) => locked ? "Cells locked" : "Cells unlocked";

    /// <summary>The three add-entity split buttons, in ribbon order (R5.18g).</summary>
    /// <remarks>
    /// A family is a menu, not an entity kind: the Add activity menu mixes activities, a
    /// delay event and procurement rows because that is how a user thinks about them, while
    /// <see cref="GanttEntityType"/> describes how they render. The mapping below is the menu
    /// structure, and a test asserts every menu item the XML declares belongs to a family.
    /// </remarks>
    internal enum AddEntityFamily
    {
        /// <summary>The Add activity split button.</summary>
        Activity = 0,

        /// <summary>The Add milestone split button.</summary>
        Milestone = 1,

        /// <summary>The Add elements split button.</summary>
        Element = 2,
    }

    /// <summary>The add-entity split buttons' remembered picks and mappings.</summary>
    private readonly EntityAddMenuModel _addMenu;

    /// <summary>The family a type's menu belongs to, or <see langword="null"/> when no menu offers it.</summary>
    /// <param name="type">The entity type.</param>
    /// <returns>The family, or null for a type the ribbon cannot add from a split button.</returns>
    internal static AddEntityFamily? FamilyOf(GanttEntityType type) => EntityAddMenuModel.FamilyOf(type);

    /// <summary>The family's default type, which is what its primary adds before any pick.</summary>
    /// <param name="family">The split-button family.</param>
    /// <returns>The default entity type.</returns>
    internal static GanttEntityType DefaultTypeFor(AddEntityFamily family) =>
        EntityAddMenuModel.DefaultTypeFor(family);

    /// <summary>
    /// The type the family's primary button will add: the last menu pick, or the family
    /// default when that pick is not currently permitted.
    /// </summary>
    /// <param name="family">The split-button family.</param>
    /// <returns>The entity type the primary action would add right now.</returns>
    /// <remarks>
    /// The fallback is what keeps the primary usable. A Critical Interval is offered only when
    /// a row can own one; if the user picked it while it was available and later removed the
    /// last eligible parent, the primary must not stay pointed at an action the menu itself
    /// now disables. The permission question is asked through the same <c>getEnabled</c>
    /// truth table the menu item uses, so the two cannot disagree.
    /// </remarks>
    internal GanttEntityType PrimaryTypeFor(AddEntityFamily family) => _addMenu.PrimaryTypeFor(family);

    /// <summary>Records a menu pick so that family's primary follows it.</summary>
    /// <param name="type">The type the menu action just added.</param>
    /// <remarks>
    /// Recording happens on the way to the command, not on success: the user's choice is what
    /// the primary should remember, and a refused add is still a choice they made. The
    /// family's primary label is invalidated so Excel asks for it again.
    /// </remarks>
    internal void RememberAddedType(GanttEntityType type)
    {
        if (_addMenu.Remember(type) is { } family)
        {
            InvalidateControl(EntityAddMenuModel.PrimaryControlIdFor(family));
        }
    }

    /// <summary>The ribbon id of a family's primary button.</summary>
    /// <param name="family">The split-button family.</param>
    /// <returns>The control id.</returns>
    internal static string PrimaryControlIdFor(AddEntityFamily family) =>
        EntityAddMenuModel.PrimaryControlIdFor(family);

    /// <summary>The family a primary button id belongs to, or <see langword="null"/>.</summary>
    /// <param name="controlId">The control id.</param>
    /// <returns>The family, or null when the id is not one of the three primaries.</returns>
    internal static AddEntityFamily? FamilyOfPrimary(string? controlId) =>
        EntityAddMenuModel.FamilyOfPrimary(controlId);

    /// <summary>
    /// The visible label for an add-entity split button's primary, projected from the
    /// catalogue so no display name is authored twice.
    /// </summary>
    /// <param name="controlId">The primary's control id.</param>
    /// <param name="state">The state service holding the remembered choice.</param>
    /// <returns>The catalogue display name, or an empty string for an unknown id.</returns>
    internal static string AddEntityPrimaryLabel(string? controlId, RibbonStateService state)
    {
        ArgumentNullException.ThrowIfNull(state);
        return FamilyOfPrimary(controlId) is { } family
            ? EntityTypeCatalog.Format(state.PrimaryTypeFor(family))
            : string.Empty;
    }

    internal static string AddEntityPrimaryGlyph(GanttEntityType type) =>
        EntityAddMenuModel.AddEntityPrimaryGlyph(type);

    /// <summary>
    /// The picture for an add-entity primary, read from the same remembered choice the
    /// label reads.
    /// </summary>
    /// <param name="controlId">The primary's control id.</param>
    /// <param name="state">The state service holding the remembered choice.</param>
    /// <returns>The picture, or null when the id is not one of the three primaries.</returns>
    internal static object? AddEntityPrimaryImage(string? controlId, RibbonStateService state)
    {
        ArgumentNullException.ThrowIfNull(state);
        return FamilyOfPrimary(controlId) is { } family
            ? RibbonGlyphAssets.ForState(AddEntityPrimaryGlyph(state.PrimaryTypeFor(family)), 32)
            : null;
    }

    /// <summary>
    /// Gets the CHART toggle's current label, read from the same preference object the protection
    /// port uses, so the wording cannot disagree with what the sheet enforces.
    /// </summary>
    /// <param name="control">The Ribbon control, or <see langword="null"/>.</param>
    /// <returns>The label for the current state.</returns>
    internal static string GetToggleChartLockLabel(IRibbonControl? control)
    {
        _ = control;
        return ChartLockLabel(ProtectionPreferences.Shared.ChartLocked);
    }

    /// <summary>
    /// Gets the CELL toggle's current label, the parallel of <see cref="GetToggleChartLockLabel"/>.
    /// </summary>
    /// <param name="control">The Ribbon control, or <see langword="null"/>.</param>
    /// <returns>The label for the current state.</returns>
    internal static string GetToggleCellLockLabel(IRibbonControl? control)
    {
        _ = control;
        return CellLockLabel(!ProtectionPreferences.Shared.CellsUnlocked);
    }

    /// <summary>
    /// Gets the CHART toggle's picture for the current state (D1, D7): the closed padlock while
    /// the chart is locked, the open one while it is released.
    /// </summary>
    /// <param name="control">The Ribbon control, or <see langword="null"/>.</param>
    /// <returns>The <c>IPictureDisp</c> the host displays, or null when the asset is missing.</returns>
    /// <remarks>
    /// Read from the same <see cref="ProtectionPreferences"/> the label and the protection port
    /// read, so the glyph, the wording and what the sheet enforces cannot disagree.
    /// </remarks>
    internal static object? GetToggleChartLockImage(IRibbonControl? control)
    {
        _ = control;
        return RibbonGlyphAssets.ForState(
            ProtectionPreferences.Shared.ChartLocked
                ? RibbonGlyphCatalog.ChartLockClosed
                : RibbonGlyphCatalog.ChartLockOpen,
            16);
    }

    /// <summary>
    /// Gets the CELL toggle's picture for the current state; the parallel of
    /// <see cref="GetToggleChartLockImage"/>.
    /// </summary>
    /// <param name="control">The Ribbon control, or <see langword="null"/>.</param>
    /// <returns>The <see cref="object"/> the host displays, or null when the asset is missing.</returns>
    internal static object? GetToggleCellLockImage(IRibbonControl? control)
    {
        _ = control;
        return RibbonGlyphAssets.ForState(
            ProtectionPreferences.Shared.CellsUnlocked
                ? RibbonGlyphCatalog.CellLockOpen
                : RibbonGlyphCatalog.CellLockClosed,
            16);
    }

    /// <summary>
    /// Gets whether the automatic-refresh toggle is pressed, which is the switch's state (R5.20).
    /// </summary>
    /// <param name="control">The Ribbon control, or <see langword="null"/>.</param>
    /// <returns><see langword="true"/> while the automatic refresh is enabled.</returns>
    /// <remarks>
    /// Pressed means enabled, which is the conventional reading of a toggle and matches the lock
    /// toggles beside it. The value comes from <see cref="AutoRefreshPreferences"/>, the same object
    /// <see cref="GanttRefreshScheduler"/> reads, so the button cannot disagree with the pipeline.
    /// </remarks>
    internal static bool GetToggleAutoRefreshPressed(IRibbonControl? control)
    {
        _ = control;
        return AutoRefreshPreferences.Shared.AutoRefreshEnabled;
    }

    /// <summary>
    /// The wording the automatic-refresh toggle shows for a state (R5.20), the parallel of
    /// <see cref="ChartLockLabel"/>.
    /// </summary>
    /// <param name="enabled">Whether the automatic refresh is enabled.</param>
    /// <returns>The control's label.</returns>
    /// <remarks>
    /// The label states the current state rather than an action, because the pressed state already
    /// says what is true. A separate function keeps the wording in one place and pins it without a
    /// host.
    /// </remarks>
    internal static string AutoRefreshLabel(bool enabled) => enabled ? "Auto refresh on" : "Auto refresh off";

    /// <summary>
    /// Gets the automatic-refresh toggle's current label (R5.20).
    /// </summary>
    /// <param name="control">The Ribbon control, or <see langword="null"/>.</param>
    /// <returns>The label for the current state.</returns>
    internal static string GetToggleAutoRefreshLabel(IRibbonControl? control)
    {
        _ = control;
        return AutoRefreshLabel(AutoRefreshPreferences.Shared.AutoRefreshEnabled);
    }

    /// <summary>Gets whether the clipboard is the selected PNG-export target (R8.8).</summary>
    /// <param name="control">The ribbon control, or null when unavailable.</param>
    /// <returns><see langword="true"/> when the main export action copies to the clipboard.</returns>
    internal static bool GetExportPngClipboardPressed(IRibbonControl? control)
    {
        _ = control;
        return PngExportPreferences.Shared.Target == PngExportTarget.Clipboard;
    }

    /// <summary>Gets whether the verified file write is the selected PNG-export target (R8.8).</summary>
    /// <param name="control">The ribbon control, or null when unavailable.</param>
    /// <returns><see langword="true"/> when the main export action writes a file.</returns>
    internal static bool GetExportPngFilePressed(IRibbonControl? control)
    {
        _ = control;
        return PngExportPreferences.Shared.Target == PngExportTarget.File;
    }

    /// <summary>Gets the Export PNG main button's label, which names its current target (R8.8).</summary>
    /// <param name="control">The ribbon control, or null when unavailable.</param>
    /// <returns>The target-specific label, so the main action's ability is visible.</returns>
    internal static string GetExportPngLabel(IRibbonControl? control)
    {
        _ = control;
        return PngExportPreferences.Shared.Target == PngExportTarget.File
            ? "Export PNG to file"
            : "Export PNG to clipboard";
    }

    /// <summary>
    /// Returns how many items the description-label dropdown offers: the row's
    /// projected positions plus the leading <c>Default</c> item that clears the
    /// cell (R5.5 ruling 5 â€” blank resolves to the style default / Auto
    /// cascade, Â§22). A pure read of the cached snapshot. Never throws.
    /// </summary>
    internal int GetDescriptionLabelCount() => RibbonDropdownProjection.GetDescriptionLabelCount(_state);

    /// <summary>
    /// Returns the label for one column menu row, stating that column's CURRENT
    /// visibility: <c>Type (shown)</c> or <c>Type (hidden)</c>.
    /// </summary>
    /// <param name="itemId">The menu row's id, <c>col</c> + the column display name.</param>
    /// <returns>The row label, or an empty string when the id names no offered column.</returns>
    /// <remarks>
    /// The label says which state it is in rather than naming an action, so it cannot
    /// contradict the tick beside it. It is also the channel a screen reader reads: a
    /// tick is silent, so the two state the same fact.
    /// </remarks>
    internal string GetColumnVisibilityLabel(string? itemId) =>
        !TryParseColumnItemId(itemId, out string? name)
            ? string.Empty
            : _hiddenColumns.Contains(name) ? name + " (hidden)" : name + " (shown)";

    /// <summary>
    /// Returns the image for one column menu row (R5.18h): the tick when that column is
    /// shown, the dash when it is hidden.
    /// </summary>
    /// <param name="itemId">The menu row's id, <c>col</c> + the column display name.</param>
    /// <returns>The row's picture, or null when the id names no offered column or the
    /// glyph is unavailable.</returns>
    /// <remarks>
    /// The 16 px pair is served: a menu row is a normal-height row, so a 32 px picture
    /// would set the row height itself — the taller rows the owner reported.
    /// </remarks>
    internal object? GetColumnVisibilityImage(string? itemId) =>
        TryParseColumnItemId(itemId, out string? name)
            ? RibbonGlyphAssets.ForState(
                _hiddenColumns.Contains(name)
                    ? RibbonGlyphCatalog.ColumnHidden
                    : RibbonGlyphCatalog.ColumnVisible,
                16)
            : null;

    /// <summary>
    /// Applies the automatic-refresh switch from the ribbon: records it, discards any pass already
    /// inside its debounce window, and persists it to the workbook (R5.20).
    /// </summary>
    /// <param name="enabled">The state the toggle has moved to.</param>
    /// <remarks>
    /// <para>
    /// <b>The requested state is assigned, never flipped</b>, so a duplicate or re-entrant callback
    /// cannot invert the user's intent — the same rule the lock toggles follow.
    /// </para>
    /// <para>
    /// <b>Switching off cancels the pending pass.</b> A pass queued before the click would render
    /// after it, which is exactly the surprise the switch exists to remove; cancelling also clears
    /// the sticky command flag, so the first edit after switching back on is not swallowed as a
    /// command's own write. Switching on schedules nothing: the next chart-affecting edit or an
    /// explicit Refresh reconciles, so the switch itself costs no pass.
    /// </para>
    /// <para>
    /// <b>Persisted last.</b> The runtime switch is applied before the write, because the click must
    /// take effect even when the workbook cannot record it; a refused write is reported and the
    /// choice simply does not survive reopening. The write is the single
    /// <see cref="GanttAutoRefresh.SettingKey"/> row, so no other setting is touched.
    /// </para>
    /// </remarks>
    internal void SetAutoRefresh(bool enabled)
    {
        AutoRefreshPreferences.Shared.AutoRefreshEnabled = enabled;

        if (!enabled)
        {
            _eventWiring?.CancelPendingRefresh();
        }

        Dictionary<string, string> values = new(StringComparer.Ordinal)
        {
            [GanttAutoRefresh.SettingKey] = GanttAutoRefresh.Format(enabled),
        };
        ConfigWriteOutcome? write = _catalogueWriter?.WriteSettings(values);
        if (write is not null && !write.Succeeded)
        {
            PresentWarning($"Failed to persist the automatic refresh setting: {write.Refusal}");
        }

        InvalidateControl(RibbonControlIds.ToggleAutoRefresh);

        // The ribbon is a projection of the table and is never suspended. Cancelling the
        // pending timer above can therefore discard a projection queued by the last edit,
        // so flush one here to publish the switch's own state.
        RefreshAfterTableChange();

        // Deliberately no tab restore. The settings write rewrites the table in place
        // (ADR-0007 D4a), so it does not perturb the host's selection context and does not
        // activate the contextual Table Design tab; an unconditional ActivateTab here would
        // refocus a tab that never moved (owner report 2026-11-28).
    }

    /// <summary>
    /// Flips one column's visibility from the split button's menu: parsed through the Core
    /// contract (an unknown id is ignored), then applied, persisted and compensated through
    /// <see cref="ApplyHiddenColumns"/>. Never throws.
    /// </summary>
    /// <param name="selectionId">The selected item ID, or null in tests.</param>
    internal void ToggleColumnVisibility(string? selectionId)
    {
        if (!TryParseColumnItemId(selectionId, out string? columnName))
        {
            return;
        }

        ColumnVisibilityOutcome outcome = GanttColumnVisibility.Toggle(_hiddenColumns, columnName);
        if (!outcome.Succeeded)
        {
            // A resolved item id always names an offered column, so this branch is a
            // defensive stop rather than a user-facing refusal. The last-column refusal
            // was removed by ADR-0065 D1.
            return;
        }

        ApplyHiddenColumns(outcome.Hidden!);
    }

    /// <summary>
    /// Toggles the whole offered set from the split button's primary (R5.22, ADR-0065 D3):
    /// none hidden hides all six; any hidden — including a partial state — shows all six.
    /// Never throws.
    /// </summary>
    internal void ToggleAllColumnVisibility()
    {
        ColumnVisibilityOutcome outcome = GanttColumnVisibility.ToggleAll(_hiddenColumns);
        ApplyHiddenColumns(outcome.Hidden!);
    }

    /// <summary>
    /// The split button's primary label: the ACTION the next press will take, because a
    /// split button has no pressed state (ADR-0065 D3).
    /// </summary>
    /// <returns><c>Hide all columns</c> when none is hidden, otherwise <c>Show all columns</c>.</returns>
    internal string GetColumnVisibilityAllLabel() =>
        _hiddenColumns.Count == 0 ? "Hide all columns" : "Show all columns";

    /// <summary>
    /// Applies, persists and compensates one column-visibility change. Both the per-column
    /// row and the all/none primary go through this one path, so the sheet, the setting and
    /// the ribbon cannot describe different states. Never throws.
    /// </summary>
    /// <param name="next">The candidate hidden set from the Core contract.</param>
    /// <remarks>
    /// <para>
    /// <b>The worksheet is applied before the setting is written.</b> A persist that
    /// succeeded while the hide failed would record a choice the sheet does not show.
    /// </para>
    /// <para>
    /// <b>A refused persist is compensated.</b> The next Refresh measures the sheet, so a
    /// sheet left hidden while the setting still says visible would make the measurement pass
    /// a hidden column's zero width to the grid and refuse. The previous set is re-applied
    /// before the warning, so the two authorities stay together.
    /// </para>
    /// </remarks>
    private void ApplyHiddenColumns(IReadOnlySet<string> next)
    {
        ArgumentNullException.ThrowIfNull(next);

        IReadOnlySet<string> previous = _hiddenColumns;

        // ADR-0078 D4: applying through a null chart hides the columns on the workbook's FIRST
        // chart while the user is looking at another sheet. One resolution serves both the write
        // and its compensation, so the two cannot name different charts (plan §15.5 C7).
        if (!TryGetChartTarget(out GanttChartRef? chart))
        {
            _commandBoundary?.WriteTechnicalRecord(
                string.Create(
                    CultureInfo.InvariantCulture,
                    $"gantt.ribbon columns refused=no-active-chart chart=none requested={next.Count}"));
            PresentWarning("The column visibility could not be applied: no Gantt chart is active.");
            return;
        }

        ColumnVisibilityPortOutcome applied = _columnVisibilityPort is { } port
            ? port.Apply(next, chart)
            : ColumnVisibilityPortOutcome.Ok(next);
        if (!applied.Succeeded)
        {
            PresentWarning($"The column visibility could not be applied: {applied.Refusal}.");
            return;
        }

        Dictionary<string, string> values = new(StringComparer.Ordinal)
        {
            [GanttColumnVisibility.SettingKey] = GanttColumnVisibility.Format(next),
        };
        ConfigWriteOutcome? write = _catalogueWriter is { } writer
            ? WriteSettingsForActiveChart(writer, values)
            : null;
        if (write is not null && !write.Succeeded)
        {
            ColumnVisibilityPortOutcome restored = _columnVisibilityPort is { } restorePort
                ? restorePort.Apply(previous, chart)
                : ColumnVisibilityPortOutcome.Ok(previous);
            PresentWarning(
                restored.Succeeded
                    ? $"Failed to persist the column visibility: {write.Refusal}"
                    : $"Failed to persist the column visibility: {write.Refusal}; "
                        + $"the previous state could not be restored: {restored.Refusal}.");
            return;
        }

        _hiddenColumns = new HashSet<string>(next, StringComparer.Ordinal);
        _state = WithMeasurement(_state, MeasurePlot(_hiddenColumns));

        // A split button caches its primary and its menu rows separately: invalidate all
        // three surfaces together or the label/tick can keep saying the previous state.
        InvalidateControl(RibbonControlIds.ColumnsSplitButton);
        InvalidateControl(RibbonControlIds.ColumnVisibilityAll);
        InvalidateControl(RibbonControlIds.ColumnsMenu);
        foreach (string name in GanttColumnVisibility.ToggleableColumnNames)
        {
            InvalidateControl(RibbonControlIds.ColumnItemPrefix + GanttColumnVisibility.RibbonItemId(name));
        }

        // The width has no readout label since 2026-11-27: the width box carries it, and
        // hiding a column changes the measured width that box reports.
        InvalidateControl(RibbonControlIds.SizeWidthCm);

        // Deliberately no tab restore: the settings write is in place (ADR-0007 D4a) and the
        // hide/unhide does not move the active tab. The restore was itself the reported
        // flicker (owner report 2026-11-28), so it is removed rather than fired
        // unconditionally.
        ScheduleAutomaticRefresh();
    }

    /// <summary>
    /// Parses an item ID back to a column name: the prefix stripped, then validated
    /// through the Core contract, so an id the dropdown never issued is ignored rather
    /// than toggling whatever its suffix happens to spell.
    /// </summary>
    /// <param name="itemId">The item ID, or null.</param>
    /// <param name="columnName">The column name when the id parses.</param>
    /// <returns>Whether the id names an offered column.</returns>
    private static bool TryParseColumnItemId(
        string? itemId,
        [System.Diagnostics.CodeAnalysis.NotNullWhen(true)] out string? columnName)
    {
        columnName = null;
        if (itemId is null
            || !itemId.StartsWith(RibbonControlIds.ColumnItemPrefix, StringComparison.Ordinal))
        {
            return false;
        }

        // The id suffix is a slug, not the display name (RibbonX ids reject a space),
        // so the Core resolver owns the inverse mapping.
        string candidate = itemId[RibbonControlIds.ColumnItemPrefix.Length..];
        return GanttColumnVisibility.TryResolveRibbonItemId(candidate, out columnName);
    }

    /// <summary>
    /// Seeds the hidden set from the live table, so the dropdown states what the sheet
    /// shows rather than what a stale setting claims. A refused read leaves the last
    /// known set alone: a tick is decoration, and losing it is better than reporting a
    /// hide that never happened.
    /// </summary>
    /// <remarks>
    /// <b>Refused when a wired locator names no chart (plan §16.10 C7c).</b> Seeding from the
    /// workbook's FIRST chart would tick boxes for a sheet the user is not looking at (ADR-0078 D4).
    /// A refused seed leaves the last known set standing, exactly as a host refusal does, because
    /// this read seeds a model rather than answering a write. A session with no locator keeps the
    /// plain read: that path has no chart to name and is the pre-activation and test path.
    /// </remarks>
    private void LoadColumnVisibilityFromWorksheet()
    {
        if (!TryGetChartTarget(out GanttChartRef? chart))
        {
            // No interpolation: this record carries no values, so no culture can reach it.
            _commandBoundary?.WriteTechnicalRecord(
                "gantt.ribbon columns seed refused=no-active-chart chart=none");
            return;
        }

        if (_columnVisibilityPort?.ReadHidden(chart) is not { Succeeded: true, Hidden: { } hidden })
        {
            return;
        }

        _hiddenColumns = new HashSet<string>(hidden, StringComparer.Ordinal);
    }

    /// <summary>
    /// Returns the item ID at <paramref name="index"/>: <c>Default</c> for the
    /// leading clear item, otherwise the position's enum name. Index 0 is
    /// always Default because the clear item is always offered. A pure read of
    /// the cached snapshot; an out-of-range index yields an empty string, which
    /// Excel treats as an empty item. Never throws.
    /// </summary>
    /// <param name="index">The zero-based item index.</param>
    internal string GetDescriptionLabelItemID(int index) =>
        RibbonDropdownProjection.GetDescriptionLabelItemID(_state, index);

    /// <summary>
    /// Returns the user-facing label at <paramref name="index"/> (R5.5 ruling
    /// 3: the enum name is never shown verbatim â€” <c>Inside</c> reads
    /// <c>Centre</c>, <c>None</c> reads <c>None (hide)</c>, and the splitter
    /// positions read as their meaning). A pure read of the cached snapshot; an
    /// out-of-range index yields an empty string. Never throws.
    /// </summary>
    /// <param name="index">The zero-based item index.</param>
    internal string GetDescriptionLabelItemLabel(int index) =>
        RibbonDropdownProjection.GetDescriptionLabelItemLabel(_state, index);

    /// <summary>
    /// Returns the selected item index: 0 (<c>Default</c>) when the row's cell
    /// is blank, otherwise one past the position's place in the projected
    /// options. A position outside the projected set resolves to
    /// <c>Default</c> rather than an unmatched index, because such a cell could
    /// only exist before this control existed. A pure read of the cached
    /// snapshot. Never throws.
    /// </summary>
    internal int GetDescriptionLabelSelectedIndex() =>
        RibbonDropdownProjection.GetDescriptionLabelSelectedIndex(_state);

    /// <summary>
    /// Applies one description-label selection to the selected row: the item ID is
    /// parsed through the catalogue (<c>Default</c> clears the cell, an unknown
    /// ID is refused â€” never defaulted), the command runs, and the ribbon
    /// refreshes so the dropdown reflects the written cell (R1.5 D3). Never
    /// throws.
    /// </summary>
    /// <param name="selectionId">The selected item ID, or null in tests.</param>
    internal void SetDescriptionLabelPosition(string? selectionId)
    {
        if (!EntityTypeCatalog.TryParseLabelSelection(selectionId, out GanttLabelPosition? position))
        {
            return;
        }

        SetDescriptionLabelCommand.RunForExcel(position);
        Refresh();
    }

    /// <summary>
    /// Returns how many items the custom-style dropdown offers: a leading
    /// <c>None</c> clear item plus the user-created (non-built-in) style keys
    /// of the configuration registry in catalogue order (R5.6a). Always at
    /// least 1 so Excel never queries an out-of-range index. A pure read of
    /// the cached snapshot. Never throws.
    /// </summary>
    internal int GetCustomStyleCount() => RibbonDropdownProjection.GetCustomStyleCount(_state);

    /// <summary>
    /// Returns the item ID at <paramref name="index"/>: <c>None</c> for the
    /// leading clear item (blank key clears the row's StyleKey cell),
    /// otherwise the style key itself. A pure read of the cached snapshot.
    /// Never throws.
    /// </summary>
    /// <param name="index">The zero-based item index.</param>
    internal string GetCustomStyleItemID(int index) =>
        RibbonDropdownProjection.GetCustomStyleItemID(_state, index);

    /// <summary>
    /// Returns the user-facing label at <paramref name="index"/>: <c>None</c>
    /// for the clear item, otherwise the style key shown verbatim. A pure
    /// read of the cached snapshot. Never throws.
    /// </summary>
    /// <param name="index">The zero-based item index.</param>
    internal string GetCustomStyleItemLabel(int index) =>
        RibbonDropdownProjection.GetCustomStyleItemLabel(_state, index);

    /// <summary>
    /// Returns the selected item index: 0 for <c>None</c> when the cell is
    /// blank, names a built-in preset, or no single style-key row is
    /// selected; otherwise the row's stored custom key's place in the
    /// projected options plus 1. Excel's dropDown requires a valid
    /// zero-based index, so -1 is never returned (matching the date-label
    /// and description-label dropdowns). A pure read of the cached
    /// snapshot. Never throws.
    /// </summary>
    internal int GetCustomStyleSelectedIndex() =>
        RibbonDropdownProjection.GetCustomStyleSelectedIndex(_state);

    /// <summary>
    /// Applies one custom-style selection to the selected row: <c>None</c>
    /// clears the row's StyleKey cell, otherwise the item ID IS the style
    /// key. The command runs and the ribbon refreshes so the dropdown
    /// reflects the written cell (R1.5 D3). Never throws.
    /// </summary>
    /// <param name="styleKey">The selected item ID (<c>None</c> clears), or null in tests.</param>
    internal void SetCustomStyleKey(string? styleKey)
    {
        if (string.IsNullOrWhiteSpace(styleKey) || styleKey == RibbonDropdownProjection.NoneItem)
        {
            styleKey = string.Empty;
        }

        SetStyleKeyCommand.RunForExcel(styleKey.Trim());
        Refresh();
    }

    /// <summary>
    /// Returns how many items the date-label dropdown offers: the
    /// selected row's allowed date-label choices, projected from its
    /// <c>Type</c> (R5.14 D1/D4 â€” the projected set already includes
    /// <c>Auto</c>, so there is no separate leading clear item). A
    /// pure read of the cached snapshot. Never throws.
    /// </summary>
    internal int GetDateLabelCount() => RibbonDropdownProjection.GetDateLabelCount(_state);

    /// <summary>
    /// Returns the item ID at <paramref name="index"/>: the leading
    /// <c>Auto</c> choice carries the <c>Default</c> clear-ID (selecting
    /// it clears the cell to blank = Auto per R5.14 D3), and every other
    /// choice carries its enum name. A pure read of the cached snapshot;
    /// an out-of-range index yields an empty string, which Excel treats
    /// as an empty item. Never throws.
    /// </summary>
    /// <param name="index">The zero-based item index.</param>
    internal string GetDateLabelItemID(int index) =>
        RibbonDropdownProjection.GetDateLabelItemID(_state, index);

    /// <summary>
    /// Returns the user-facing label at <paramref name="index"/> (the
    /// enum name is never shown verbatim; <see cref="RibbonDropdownProjection.DateLabelDisplayText"/>
    /// is the single wording authority). A pure read of the cached
    /// snapshot; an out-of-range index yields an empty string. Never throws.
    /// </summary>
    /// <param name="index">The zero-based item index.</param>
    internal string GetDateLabelItemLabel(int index) =>
        RibbonDropdownProjection.GetDateLabelItemLabel(_state, index);

    /// <summary>
    /// Returns the selected item index: <c>Auto</c> (index 0) when the
    /// row's cell is blank, otherwise the choice's place in the projected
    /// options. A blank cell reads as Auto (R5.14 D3), and an out-of-set
    /// position â€” only possible for a stale cell â€” also reads as Auto. A
    /// pure read of the cached snapshot. Never throws.
    /// </summary>
    internal int GetDateLabelSelectedIndex() => RibbonDropdownProjection.GetDateLabelSelectedIndex(_state);

    /// <summary>
    /// Applies one date-label selection to the selected row. The
    /// dropdown carries one of two vocabularies (owner ruling
    /// 2026-10-14): for a delineator row the item is a position,
    /// parsed through the catalogue (<c>Default</c> clears the cell
    /// to blank = Auto, an unknown ID is refused â€” never defaulted)
    /// and the placement command runs; for every other dated type
    /// the item is a which-date choice and the date-label command
    /// runs. The ribbon then refreshes so the dropdown reflects the
    /// written cell (R1.5 D3). Never throws.
    /// </summary>
    /// <param name="selectionId">The selected item ID, or null in tests.</param>
    internal void SetDateLabelPosition(string? selectionId)
    {
        if (_state.DateLabelPlacementSelectionAvailable
            && _state.DateLabelPlacementOptions is { Count: > 0 }
            && EntityTypeCatalog.TryParseDateLabelPlacementSelection(
                selectionId,
                out GanttLabelPosition? placement))
        {
            SetDateLabelPlacementCommand.RunForExcel(placement);
            Refresh();
            return;
        }

        if (!EntityTypeCatalog.TryParseDateLabelSelection(selectionId, out GanttDateLabelPosition? position))
        {
            return;
        }

        SetDateLabelCommand.RunForExcel(position);
        Refresh();
    }

    /// <summary>
    /// Invalidates the whole Ribbon so Excel re-queries every dynamic getter
    /// against the current snapshot. A no-op without a handle; a failing
    /// <c>Invalidate</c> degrades to no invalidation. Never throws.
    /// </summary>
    internal void Invalidate() => InvokeRibbon(ribbon => ribbon.Invalidate());

    /// <summary>
    /// Invalidates a single Ribbon control so Excel re-queries its dynamic
    /// getters. A null or whitespace control ID is a no-op (nothing can be
    /// addressed), and a failing call degrades to no invalidation. Never
    /// throws.
    /// </summary>
    /// <param name="controlId">The Ribbon control ID to invalidate.</param>
    internal void InvalidateControl(string? controlId)
    {
        if (string.IsNullOrWhiteSpace(controlId))
        {
            return;
        }

        InvokeRibbon(ribbon => ribbon.InvalidateControl(controlId));
    }

    /// <summary>
    /// Resets the singleton and releases everything it holds: the event
    /// subscription (detached exactly once), the ribbon handle, the injected
    /// sources, and the snapshot. Called by <see cref="AddInHost.AutoClose"/> so
    /// the next Excel session starts fresh and unload leaves no COM connection
    /// behind (docs/03-ROADMAP.md R1.6).
    /// </summary>
    internal static void Reset()
    {
        lock (_instanceGate)
        {
            _instance?.Teardown();
            _instance = null;
        }
    }

    private RibbonState CaptureSnapshot(RibbonState previous, SnapshotProbeFacts facts)
    {
        SnapshotSources sources = new(
            ApplicationAdapter: _applicationAdapter,
            LogAvailableSource: _logAvailabilitySource,
            SelectionIdentifier: _selectionIdentifier,
            TableReader: ActiveTableReader(),
            CatalogueReader: _catalogueReader,
            LastTableRows: _lastTableRows,
            CommandBoundary: _commandBoundary);

        return RibbonSnapshotFactory.Capture(sources, previous, facts);
    }

    /// <summary>
    /// Handles one selection change: re-captures the snapshot and invalidates
    /// the description-label, date-label, and custom-style dropdowns and the two
    /// shape-lock buttons. Only those five controls are invalidated, so moving
    /// the selection does not re-query every getter on the ribbon. Never throws.
    /// </summary>
    /// <remarks>
    /// <b>The shape buttons are not optional here.</b> Their enablement is not in
    /// <see cref="RibbonState"/>: "Unlock shape" asks whether the current selection is
    /// one shape this add-in drew, and "Lock shapes" whether anything is unlocked. Excel
    /// caches a button's <c>getEnabled</c> result from load or the last invalidation, so
    /// without these two lines the pair keeps the state it had when the ribbon was
    /// built â€” disabled, because nothing was selected then â€” no matter what the user
    /// clicks afterwards. Reported live 2026-11-09: "ribbon buttons for lock and unlock
    /// shapes are disabled yet everything is locked, why can i not unlock them". The
    /// only other invalidation for them is inside the two commands, and neither can run
    /// until the button is enabled, so the pair could never enable itself.
    /// </remarks>
    private void OnSelectionChanged()
    {
        // CA1031: runs inside an Excel event dispatch; a failure must not
        // escape into Excel.
#pragma warning disable CA1031
        try
        {
            _state = CaptureSnapshot(
                _state,
                new SnapshotProbeFacts(SheetInitialised: _state.SheetInitialised));
            InvalidateControl(RibbonControlIds.DescriptionLabel);
            InvalidateControl(RibbonControlIds.DateLabel);
            InvalidateControl(RibbonControlIds.CustomStyle);

            // R5.9b: the structural gates follow the active row, so moving the
            // cursor must re-ask them; without these five lines Excel keeps the
            // state each button had when the ribbon was built.
            InvalidateControl(RibbonControlIds.PromoteToParent);
            InvalidateControl(RibbonControlIds.DemoteToChild);
            InvalidateControl(RibbonControlIds.MoveUp);
            InvalidateControl(RibbonControlIds.MoveDown);
            InvalidateControl(RibbonControlIds.Remove);

            // The two toggles report state rather than selection, but a command can change
            // either from anywhere, and Excel only re-asks getPressed on an invalidation.
            InvalidateControl(RibbonControlIds.ToggleChartLock);
            InvalidateControl(RibbonControlIds.ToggleCellLock);
        }
        catch
        {
            // Intentionally empty: the snapshot is unchanged and the next
            // refresh re-reads the selection.
        }
#pragma warning restore CA1031
    }

    /// <summary>
    /// Handles one sheet activation (R5.16b, ADR-0058). A sheet change is not a
    /// chart-affecting edit, so nothing is rendered here; the workbook is
    /// re-read so the active-sheet gate reflects the sheet the user just
    /// entered, and <see cref="Refresh"/> then restores the add-in tab when the
    /// Gantt sheet is the active one. Never throws.
    /// </summary>
    private void OnSheetActivated()
    {
        _eventWiring?.CancelPendingRefresh();

        // The read happens first, so the chart-entry reconcile sees the entered chart's marker
        // (R5.26 D3/D4). Refresh is a snapshot read, not a chart render, so entry still renders
        // nothing (ADR-0058).
        Refresh();
        ReconcileProtection();
    }

    /// <summary>
    /// Makes the add-in tab the active tab when the Gantt sheet is the active
    /// sheet and the surface is <see cref="RibbonMode.Ready"/> (owner ruling
    /// D-4, ADR-0058). Called at the end of every refresh and on every sheet
    /// activation â€” never from a selection change, so the user is not pulled
    /// away from the tab they chose. <c>ActivateTab</c> signals S_FALSE and
    /// changes nothing while the ribbon is collapsed, so there is no error to
    /// surface. Never throws.
    /// </summary>
    internal void ActivateGanttTab()
    {
        RibbonState state = _state;
        if (state.Mode != RibbonMode.Ready || !state.ActiveSheetIsGanttSheet)
        {
            return;
        }

        InvokeRibbon(ribbon => ribbon.ActivateTab(RibbonControlIds.Tab));
    }

    /// <summary>
    /// Handles one workbook activation: the activation-only reconcile (R5.26 D2/D3/D4/D7) plus a
    /// snapshot refresh, with no chart render and no scheduled pass.
    /// </summary>
    /// <remarks>
    /// The fixed order is: forget the previous session's arming and workbook-scoped facts, reset the
    /// two protection toggles, read the configuration once, reconcile the active chart, then repaint
    /// the ribbon from that same read. The toggles are reset BEFORE the protect so a
    /// <c>ChartLocked=false</c> from the previous workbook cannot decide this workbook's
    /// <c>DrawingObjects</c> (review finding 4). Deactivate and new-workbook stay on
    /// <see cref="OnWorkbookStateChanged"/> and never reach this path.
    /// </remarks>
    private void OnWorkbookActivated()
    {
        _eventWiring?.CancelPendingRefresh();
        RefreshSheetCommand.ResetDeltaCache();

        // The persisted switches and the chart-current fact belong to the workbook that is now
        // active, exactly as on any other workbook change.
        _seedPersistedSwitches = true;
        ChartRenderCurrent = false;
        _lastSuccessfulSceneWarnings = [];
        _currentValidationIssues = [];
        _lastSuccessfulRenderAtUtc = null;

        RefreshSheetCommand.ResetProtectionArming();
        ProtectionPreferences.Shared.Reset();

        LoadPlotSettingsFromWorkbook();
        ReconcileProtection();
        Refresh(reloadSettings: false);
    }

    /// <summary>
    /// Handles one workbook-state change: a single refresh (snapshot capture
    /// plus one ribbon invalidation). Never throws.
    /// </summary>
    /// <remarks>
    /// This is the deactivate/new-workbook path. It deliberately does NOT reconcile protection: a
    /// deactivation names the workbook being left, and reconciling there would run the release/
    /// protect cycle twice per switch (review finding 2, R5.26 D2). Activation has its own
    /// subscription and handler above.
    /// </remarks>
    private void OnWorkbookStateChanged()
    {
        _eventWiring?.CancelPendingRefresh();
        RefreshSheetCommand.ResetDeltaCache();

        // R5.20: the switch belongs to the workbook, so the next settings read adopts this
        // workbook's stored value before the refresh below runs.
        _seedPersistedSwitches = true;

        // ADR-0055: the workbook the user has switched to may be protected from an earlier session,
        // whose UserInterfaceOnly did not survive the reopen. Forgetting the arming makes the next
        // refresh release and re-apply the protection on the sheet it actually has.
        RefreshSheetCommand.ResetProtectionArming();

        // R5.26 D7: the two toggles describe ONE sheet's protection. Without this reset a
        // ChartLocked=false set in the previous workbook decides this workbook's DrawingObjects,
        // so an open would re-protect with a weaker chart lock the user never chose here. Reset
        // BEFORE any protect runs in the refresh below.
        ProtectionPreferences.Shared.Reset();

        // Reported 2026-11-09: "the first load from save the host +/- collapse expand buttons are
        // locked". EnableOutlining is refused while protected and is not saved with the worksheet,
        // so the reopened sheet has the symbols off and only a protect on an UNPROTECTED sheet can
        // restore them. This runs BEFORE Refresh, because a refresh may refuse early (an unreadable
        // configuration, a blocked row) and leave the user with greyed-out buttons and no way to
        // fold a section. It is inert on an unprotected sheet.
        RefreshSheetCommand.RepairOutlineSymbols();

        // R8.8: the chart-current fact belongs to the workbook it was recorded for, so a
        // switch clears it until the new workbook's first completed refresh marks its own.
        ChartRenderCurrent = false;
        _lastSuccessfulSceneWarnings = [];
        _currentValidationIssues = [];
        _lastSuccessfulRenderAtUtc = null;
        Refresh();
    }

    /// <summary>
    /// Applies <paramref name="action"/> to the ribbon handle when one is
    /// available. Never throws.
    /// </summary>
    /// <param name="action">The ribbon operation to perform.</param>
    private void InvokeRibbon(Action<IRibbonUI> action)
    {
        IRibbonUI? ribbon = _ribbon;
        if (ribbon is null)
        {
            return;
        }

        // CA1031: a failing ribbon call must never propagate into Excel â€” the
        // only consequence is a stale control until the next invalidation.
#pragma warning disable CA1031
        try
        {
            action(ribbon);
        }
        catch
        {
            // Intentionally empty: see the invalidation rationale above.
        }
#pragma warning restore CA1031
    }

    /// <summary>
    /// Releases session state on <see cref="Reset"/>: detaches the subscription
    /// first, then drops every injected reference and the snapshot.
    /// </summary>
    private void Teardown()
    {
        _eventWiring?.DetachAll();
        _eventWiring = null;
        _ribbon = null;
        _applicationAdapter = null;
        _logAvailabilitySource = null;
        _selectionIdentifier = null;
        _catalogueWriter = null;
        _catalogueReader = null;
        _tableReader = null;
        _chartLocator = null;
        _panelGridMeasurementPort = null;
        _columnVisibilityPort = null;
        _protectionReconciler = null;
        _activeChartProtectsGanttSheet = null;
        _hiddenColumns = new HashSet<string>(StringComparer.Ordinal);

        // The presenters are restored to their defaults too. An injected
        // presenter is a test seam: leaving it in place would let one test's
        // collector receive another test's message, which is how a warning
        // test passes for the wrong reason.
        _errorPresenter = CommandErrorDialog.Show;
        _warningPresenter = RibbonStatusBar.Warn;
        _commandBoundary = CommandBoundary.Instance;
        AutoRefreshPreferences.Shared.AutoRefreshEnabled = true;

        _state = RibbonState.Initial;
        _lastSuccessfulSceneWarnings = [];
        _currentValidationIssues = [];
        _lastSuccessfulRenderAtUtc = null;
    }
}
