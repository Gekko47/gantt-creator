using System.Diagnostics;
using System.Globalization;
using GanttCreator.Core;
using GanttCreator.Core.Scene;
using GanttCreator.Office;

namespace GanttCreator.AddIn;

/// <summary>
/// The Ribbon entry point for Refresh: it checks the orchestrator is available,
/// invokes it exactly once, and presents whatever it returns (R4.8A D1).
/// </summary>
/// <remarks>
/// <para>
/// <b>Why this holds no orchestration.</b> The pipeline order, the
/// validate-before-mutate rule, and the step ownership all live in
/// <see cref="IGanttRefreshOrchestrator"/>. A command that also sequenced the steps
/// would be a second copy of that order, and the copy is the one that would drift —
/// the callback is the file people edit when adding a feature, and the service is the
/// file they forget exists.
/// </para>
/// <para>
/// The command's whole job is the boundary work: resolve the live dependencies,
/// call once, and translate the outcome into a user-visible presentation. A
/// presenter failure is contained so a dialog error can never escape into Excel.
/// </para>
/// </remarks>
internal static class RefreshSheetCommand
{
    private static readonly ShapeDeltaCache _shapeDeltaCache = new();

    /// <summary>
    /// The session's arming memory (ADR-0055). It must outlive one orchestrator, because the live
    /// composition builds a new one for every refresh.
    /// </summary>
    private static readonly ProtectionArmingState _protectionArming = ProtectionArmingState.Shared;

    /// <summary>
    /// The session's protection-ownership flag, shared with every adapter's guard so the add-in's
    /// own protection does not block its own writes.
    /// </summary>
    private static readonly ProtectionOwnershipSource _protectionOwnership = ProtectionOwnershipSource.Shared;

    /// <summary>
    /// One release window per chart, so nesting is by depth across commands: Add activity opens it,
    /// the refresh it triggers opens it again, and only the outermost scope re-protects.
    /// </summary>
    /// <remarks>
    /// Keyed by chart because a window now holds its chart from construction (plan §16.11 stage 2): a
    /// single shared window would have to be retargeted on every <c>Open</c>, which is how a nested
    /// command could release one chart's sheet and re-protect another's. Touched only from the Excel
    /// main thread.
    /// </remarks>
    private static readonly Dictionary<GanttChartId, WorksheetProtectionWindow> _protectionWindows = [];

    /// <summary>Resolves the release window for this chart (ADR-0055).</summary>
    /// <param name="application">The Excel application object.</param>
    /// <param name="chart">The chart the window covers, or null for the workbook's first chart.</param>
    /// <returns>The window for that chart.</returns>
    /// <remarks>
    /// One instance per chart because the depth is the mechanism: a per-call window would let the
    /// refresh re-protect the sheet while the command that triggered it still has to write. The
    /// application object is a stable Excel-owned root for the session, so the port built from the
    /// first one stays valid.
    /// </remarks>
    private static WorksheetProtectionWindow ProtectionWindowFor(object? application, GanttChartRef? chart)
    {
        GanttChartId key = ProtectionArmingState.ArmingKeyFor(chart);
        if (!_protectionWindows.TryGetValue(key, out WorksheetProtectionWindow? window))
        {
            // The same sink the window uses, so a live log carries the outline-symbol state a
            // protect found and left next to the window's own open/close line. Both refresh paths
            // share this window, so the surrounding lines are what separate them.
            window = new WorksheetProtectionWindow(
                new ExcelWorksheetProtectionPort(application, CommandBoundary.Instance.WriteTechnicalRecord),
                _protectionArming,
                chart,
                CommandBoundary.Instance.WriteTechnicalRecord);
            _protectionWindows[key] = window;
        }

        return window;
    }

    /// <summary>
    /// Opens the ADR-0055 release window for a command that changes the sheet's structure or shapes.
    /// </summary>
    /// <param name="chart">
    /// The chart whose sheet the command edits, or <see langword="null"/> for the workbook's first
    /// chart. A duplicated chart must be named here, or the window releases another chart's sheet.
    /// </param>
    /// <param name="releaseForeignProtection">
    /// <see langword="true"/> to also release protection the add-in cannot prove it armed, and
    /// re-apply it when the window closes.
    /// </param>
    /// <returns>The scope that re-applies protection when the command finishes.</returns>
    /// <remarks>
    /// <para>
    /// The row commands share the refresh's window instance, so a command that inserts a row and then
    /// triggers a render releases once and protects once, at the outermost boundary. Cell-only
    /// commands do not need this: the live measurement shows a protected sheet still accepts cell
    /// writes.
    /// </para>
    /// <para>
    /// <b>Foreign protection.</b> Arming is a session fact that is forgotten when the active workbook
    /// changes, while the sheet itself stays protected. A command that must write before any refresh
    /// has re-armed that chart therefore opens this window with
    /// <paramref name="releaseForeignProtection"/> — the same call the Fix command makes — and the
    /// window puts the protection back when it closes. Without it, Copy Editable on a chart whose
    /// protection predates the session is refused `TargetProtected` before it stages anything
    /// (live 2026-11-30 23:04:00).
    /// </para>
    /// </remarks>
    internal static IDisposable OpenProtectionWindow(
        GanttChartRef? chart = null,
        bool releaseForeignProtection = false) =>
        ProtectionWindowFor(ExcelDna.Integration.ExcelDnaUtil.Application, chart)
            .Open(releaseForeignProtection: releaseForeignProtection);

    /// <summary>
    /// Resolves the chart the user is looking at, so a command targets it (R11.3e).
    /// </summary>
    /// <param name="application">The Excel application object, or null when there is no host.</param>
    /// <returns>
    /// The active chart, or <see langword="null"/> when the active sheet is not a chart sheet —
    /// including a one-chart workbook viewed from another sheet, because a command must never act
    /// on a chart the user is not looking at.
    /// </returns>
    internal static GanttChartRef? ResolveActiveChart(object? application) =>
        new ExcelGanttChartLocator(application).FindActiveChart();

    /// <summary>The refusal shown when a ribbon command has no chart sheet to act on.</summary>
    internal const string NoActiveChartMessage =
        "Gantt Creator commands act on the chart that is active. Select a Gantt chart sheet and try again.";

    /// <summary>
    /// Resolves the active chart for a user command, presenting one refusal when the active sheet
    /// is not a chart sheet.
    /// </summary>
    /// <param name="application">The Excel application object, or null when there is no host.</param>
    /// <param name="presenter">The user-safe refusal presenter.</param>
    /// <param name="chart">The active chart on success; <see langword="null"/> on refusal.</param>
    /// <returns><see langword="true"/> when a chart was resolved.</returns>
    /// <remarks>
    /// Every sheet-mutating ribbon command resolves through this method. Without it, a command
    /// invoked from a non-chart sheet reaches its mutator with a null chart, and a null chart has
    /// always meant "the first contract table" — the silent wrong-target write ADR-0078 D4 refuses.
    /// </remarks>
    internal static bool TryResolveCommandChart(
        object? application,
        Action<string> presenter,
        out GanttChartRef? chart)
    {
        ArgumentNullException.ThrowIfNull(presenter);

        chart = ResolveActiveChart(application);
        if (chart is not null)
        {
            return true;
        }

        presenter(NoActiveChartMessage);
        return false;
    }

    internal static void ResetDeltaCache() => _shapeDeltaCache.Invalidate();

    /// <summary>
    /// Forgets that protection is armed, so the next refresh re-arms it.
    /// </summary>
    /// <remarks>
    /// Called when the active workbook changes. The workbook the user switched to may be protected
    /// from an earlier session, whose <c>UserInterfaceOnly</c> did not survive the reopen, so it
    /// refuses this add-in's writes until protection is re-applied. It is also called before the
    /// next refresh after the user opts out, so the release path runs.
    /// </remarks>
    internal static void ResetProtectionArming()
    {
        _protectionArming.InvalidateAll();

        // Ownership is remembered per sheet (ADR-0078 D7), so the previous workbook's sheet names
        // must not authorise a write in the next one. Arming and ownership are forgotten together:
        // they describe the same protection.
        _protectionOwnership.InvalidateAll();
    }

    /// <summary>
    /// Forgets the session's protection window, shape-delta cache and arming memory at teardown.
    /// </summary>
    /// <remarks>
    /// <para>
    /// Called by <see cref="AddInHost.AutoClose"/>. The window owns a protection port built over the
    /// Excel application object that was live when it was created, and the arming and delta cache
    /// describe one session's worksheet; none of it is valid after the add-in unloads, and the next
    /// load rebuilds each on first use. Leaving them would let a reloaded add-in write through a
    /// stale COM adapter and believe a sheet is armed that it has never protected.
    /// </para>
    /// <para>
    /// A window cannot be open here: teardown runs when Excel unloads the add-in, never inside a
    /// command scope, so dropping the reference cannot leave the sheet released.
    /// </para>
    /// </remarks>
    internal static void ResetSessionState()
    {
        _protectionWindows.Clear();
        _shapeDeltaCache.Invalidate();
        _protectionArming.InvalidateAll();
        _protectionOwnership.InvalidateAll();
    }

    /// <summary>Which entry point asked for the pass, and therefore which policy it runs.</summary>
    /// <remarks>
    /// The two paths differ ONLY by this value. They used to be two near-identical bodies — window,
    /// orchestrator, pipeline, postlude — differing by four literals, and that duplication is how
    /// three separate steps (the command schedule, the release window, the repair scope) could each
    /// be added without the chart and still compile (plan §12.3).
    /// </remarks>
    internal enum RefreshMode
    {
        /// <summary>The ribbon's Refresh: repairs what it can, re-measures the readouts, shows dialogs.</summary>
        Manual,

        /// <summary>The coalesced scheduled pass: declines both repairs, keeps the delta cache, stays silent.</summary>
        Automatic,
    }

    /// <summary>The policy the two modes differ by, in one place.</summary>
    /// <param name="RepairCells">Whether the release window unlocks the visible table's cells.</param>
    /// <param name="RepairColumnClassification">Whether the managed columns' presentation is re-asserted.</param>
    /// <param name="UseDeltaCache">Whether unchanged payload writes may be skipped.</param>
    /// <param name="Automatic">Whether the pass is scheduled (silent presenter, no re-measure).</param>
    internal readonly record struct RefreshPolicy(
        bool RepairCells,
        bool RepairColumnClassification,
        bool UseDeltaCache,
        bool Automatic);

    /// <summary>Returns the policy one mode runs.</summary>
    /// <param name="mode">The entry point's mode.</param>
    /// <returns>The four values that are the only difference between the two paths.</returns>
    /// <remarks>
    /// <b>Why the values live here.</b> The explicit Refresh repairs everything it is given — the
    /// column classification and the table's cell locks — and that is what makes the automatic pass's
    /// declining of both safe (owner ruling 2026-11-20: 19-45 ms and a 7.3 ms median respectively).
    /// One owner means a test can assert the four values without a host, and a future difference
    /// cannot be added to one body only.
    /// </remarks>
    internal static RefreshPolicy PolicyFor(RefreshMode mode) => mode == RefreshMode.Manual
        ? new RefreshPolicy(
            RepairCells: true,
            RepairColumnClassification: true,
            UseDeltaCache: false,
            Automatic: false)
        : new RefreshPolicy(
            RepairCells: false,
            RepairColumnClassification: false,
            UseDeltaCache: true,
            Automatic: true);

    /// <summary>Runs the production refresh in the current Excel session.</summary>
    /// <remarks>
    /// ADR-0078 D4: an explicit Refresh is a ribbon command, so it acts only on the chart the user is
    /// looking at. From a non-chart sheet it refuses rather than refreshing the workbook's first
    /// chart (owner report 2026-11-30).
    /// </remarks>
    internal static void RunForExcel()
    {
        object? application = ExcelDna.Integration.ExcelDnaUtil.Application;
        if (!TryResolveCommandChart(application, CommandErrorDialog.Show, out GanttChartRef? chart)
            || chart is null)
        {
            return;
        }

        Run(ChartContext.Create(chart), RefreshMode.Manual);
    }

    /// <summary>
    /// Runs a silent production refresh for the captured chart: status bar only, no dialogs.
    /// </summary>
    /// <param name="chart">
    /// The chart the change was captured against, or <see langword="null"/> for the historical
    /// first-match pass. The scheduler passes the chart it resolved when the cell changed, so a
    /// pass that runs after the user switches sheets still renders the edited chart.
    /// </param>
    internal static void RunSilentForChart(GanttChartRef chart)
    {
        ArgumentNullException.ThrowIfNull(chart);

        // Plan §13.3: the scheduler drops a burst that captured no chart before it reaches here,
        // so the automatic path names a chart by construction rather than treating null as
        // "the workbook's first chart".
        Run(ChartContext.Create(chart), RefreshMode.Automatic);
    }

    /// <summary>The one refresh flow both entry points run.</summary>
    /// <param name="context">The chart the pass renders, carried as a value (plan §15.4).</param>
    /// <param name="mode">Which entry point asked, and therefore which policy applies.</param>
    /// <remarks>
    /// <para>
    /// <b>One body (plan §12.3).</b> Everything the two paths shared — the release window, the
    /// orchestrator construction, the pipeline call, the republish on a thrown pass — is written
    /// once, and the four values they disagreed about come from <see cref="PolicyFor"/>.
    /// </para>
    /// <para>
    /// <b>The clock.</b> Click-to-plot is taken at the command's own first line. The pipeline
    /// reports <c>gantt.refresh timings total=</c>, which is only part of what the user waits for:
    /// the protection window, the ribbon state writes, the tab restore and the presenter all sit
    /// outside the pipeline, and one live session recorded <c>post ms=1944.8</c> against a pipeline
    /// <c>total=1794.1</c>. Without this figure "it feels like four seconds" cannot be checked
    /// against a number.
    /// </para>
    /// <para>
    /// <b>The window.</b> ADR-0055: the write phase runs with the add-in's protection released,
    /// because a protected sheet refuses shape creation and movement (measured; see
    /// <c>ProtectionArmingIntegrationTests</c>). The window is scoped to the pipeline ONLY: closing
    /// it restores the user's selection with <c>Range.Select()</c>, and that restore has to happen
    /// before the tab restore.
    /// </para>
    /// <para>
    /// <b>The chart.</b> R11.3e: the same chart is the target for the release, the orchestrator and
    /// the pass, so they cannot disagree about which sheet is being rebuilt.
    /// </para>
    /// </remarks>
    internal static void Run(ChartContext context, RefreshMode mode)
    {
        ArgumentNullException.ThrowIfNull(context, nameof(context));

        // CR01 proof point (3): capture the workbook generation at pass origin; the
        // postlude may publish accepted facts only if it is unchanged at publication.
        int generation = RibbonStateService.Instance.WorkbookGeneration;

        long commandStarted = Stopwatch.GetTimestamp();

        object? application = ExcelDna.Integration.ExcelDnaUtil.Application;
        RefreshPolicy policy = PolicyFor(mode);

        GanttRefreshOutcome? outcome = null;
        long refreshCompleted = Stopwatch.GetTimestamp();
        try
        {
            using IDisposable window = ProtectionWindowFor(application, context.Chart)
                .Open(repairCells: policy.RepairCells);
            GanttRefreshOrchestrator orchestrator = CreateLiveOrchestrator(
                application,
                policy.UseDeltaCache,
                policy.RepairColumnClassification,
                context);
            outcome = orchestrator.Refresh(context);
            refreshCompleted = Stopwatch.GetTimestamp();
        }
        finally
        {
            // The pass writes cells (notes, Duration, repaired cells) before it can return, so a
            // throw must not leave the ribbon describing a sheet that has moved. A completed pass
            // is republished by FinishRefresh below; this covers the path that never gets there.
            if (outcome is null)
            {
                RibbonStateService.Instance.RefreshAfterTableChange();
            }
        }

        // R9.2: the post-pipeline sequence (ribbon writes, presentation, snapshot
        // republish and tab restore) is the command's final stage. The pipeline's own
        // stages have unwound by now; this scope names the phase that remains.
        using (CommandBoundary.Instance.EnterStage("refresh.post"))
        {
            FinishRefresh(
                RibbonStateService.Instance,
                outcome,
                commandStarted,
                refreshCompleted,
                policy.Automatic ? RibbonStatusBar.Warn : CommandErrorDialog.Show,
                automatic: policy.Automatic,
                chart: context.Chart,
                generation: generation);
        }
    }

    /// <summary>
    /// Runs the post-pipeline sequence both refresh paths share: the ribbon-state
    /// writes, the one presentation of a non-success outcome, the snapshot
    /// republish, the tab restore, and the three trace records. The two paths
    /// differ only in the presenter and in whether the explicit readouts are
    /// re-measured.
    /// </summary>
    /// <param name="stateService">
    /// The ribbon state that receives the outcome. Passed rather than read from the singleton so a
    /// test can assert the effects of the postlude without an Excel host.
    /// </param>
    /// <param name="outcome">The pipeline outcome being presented.</param>
    /// <param name="commandStarted">The timestamp taken at the command's first line.</param>
    /// <param name="refreshCompleted">The timestamp taken when the pipeline returned.</param>
    /// <param name="failurePresenter">The channel a non-success outcome is presented on.</param>
    /// <param name="automatic">Whether this was a scheduled pass rather than a click.</param>
    /// <param name="chart">The chart the pass rendered; accepted facts publish against it, never
    /// the active chart at postlude time (CR01). Null keeps the legacy active-chart behaviour.</param>
    /// <param name="generation">The workbook generation captured at pass origin; a mismatch at
    /// publication refuses the accepted-fact publish (CR01 proof point 3).</param>
    /// <exception cref="ArgumentNullException"><paramref name="stateService"/> is <see langword="null"/>.</exception>
    internal static void FinishRefresh(
        RibbonStateService stateService,
        GanttRefreshOutcome outcome,
        long commandStarted,
        long refreshCompleted,
        Action<string> failurePresenter,
        bool automatic,
        GanttChartRef? chart = null,
        int? generation = null)
    {
        ArgumentNullException.ThrowIfNull(stateService);

        // CR01 proof point (3): a deferred pass that completes after a workbook switch must
        // not republish foreign facts. Generation unchanged AND (when a locator can enumerate
        // the active workbook) the captured chart still existing there, by identity
        // (ARCHITECTURE §1.3). The origin chart need not be active: same-workbook navigation
        // to another chart still publishes the origin chart's facts, chart-keyed (D1).
        bool proofOk = generation is null || generation.Value == stateService.WorkbookGeneration;
        if (proofOk && chart is not null && stateService.HasChartLocator)
        {
            proofOk = stateService.ChartExistsInActiveWorkbook(chart);
        }

        long ribbonStarted = Stopwatch.GetTimestamp();
        // Validation issues are the pass chart's table facts: published against that chart
        // (CR01), never against whichever chart is active at postlude time.
        stateService.UpdateCurrentValidationIssues(outcome.ValidationIssues, chart);

        // Store scene warnings in the Ribbon state service so the warnings panel can
        // surface them. Row-level validation issues are reported through row/cell fill
        // colours; scene-level warnings surface here.
        if (outcome.Succeeded && proofOk)
        {
            stateService.UpdateWarnings(outcome.Warnings, chart);
            stateService.MarkChartRenderCurrent(chart);

            // R9.4: publish the accepted scene's identifiers AFTER the render-current flag, so a
            // current render always carries its identifier set. The duplicate proof treats a
            // missing set as unprovable and defers rather than fabricating a duplicate.
            stateService.SetCurrentScenePrimitiveIds(outcome.ScenePrimitiveIds, chart);
            RibbonStateService.ClearStatusBar();
        }
        else if (outcome.Succeeded)
        {
            CommandBoundary.Instance.WriteTechnicalRecord(
                $"gantt.refresh drop reason=workbook-changed chart={chart?.Id.Value ?? "none"}");
        }
        else
        {
            CommandBoundary.SafePresent(
                failurePresenter,
                outcome.Message ?? "The chart could not be refreshed.");
        }

        // The ribbon is a projection of the table, not of the render: every terminal outcome
        // republishes it, refusal included. Only the render facts above are success-only.
        // The explicit path re-measures so it keeps the readouts the full Refresh produced;
        // the automatic path never did.
        stateService.RefreshAfterTableChange(
            outcome.PlotStart,
            outcome.PlotFinish,
            measurePlot: !automatic);

        // Owner ruling D-4 (ADR-0058): a refresh must not leave the user on the Table
        // Design tab, so the tab restore runs after the protection window closed (its
        // selection restore is itself a Range.Select()). It runs on a refused refresh
        // too, and is a no-op unless the surface is Ready on the Gantt sheet.
        long tabsStarted = Stopwatch.GetTimestamp();
        stateService.ActivateGanttTab();

        TracePostSteps(refreshCompleted, ribbonStarted, tabsStarted);
        TracePostPass(refreshCompleted);
        TraceCommand(commandStarted, automatic);
    }

    /// <summary>
    /// Records the command's whole elapsed time, which is the figure the user
    /// experiences as "click, then the chart appears".
    /// </summary>
    /// <param name="since">The timestamp taken at the command's first line.</param>
    /// <param name="automatic">Whether this was a scheduled refresh rather than a click.</param>
    /// <remarks>
    /// Distinct from <c>gantt.refresh timings total=</c> (the pipeline alone) and from
    /// <c>gantt.refresh post ms=</c> (the work after it). Those two can be added to
    /// nothing useful when the protection window or the ribbon work dominates, which is
    /// exactly the case this record exists to expose.
    /// </remarks>
    private static void TraceCommand(long since, bool automatic) =>
        CommandBoundary.Instance.WriteTechnicalRecord(string.Create(
            CultureInfo.InvariantCulture,
            $"gantt.refresh command ms={Stopwatch.GetElapsedTime(since).TotalMilliseconds:0.#} source={(automatic ? "automatic" : "manual")}"));

    /// <summary>Runs an injected refresh, for tests and for the R4.9 wiring.</summary>
    /// <param name="orchestrator">The refresh service to invoke.</param>
    /// <param name="presenter">The user-facing presenter for a non-success outcome.</param>
    /// <param name="context">The chart the pass targets, carried as a value.</param>
    internal static void Run(
        IGanttRefreshOrchestrator orchestrator,
        Action<string> presenter,
        ChartContext context)
    {
        ArgumentNullException.ThrowIfNull(orchestrator);
        ArgumentNullException.ThrowIfNull(presenter);
        ArgumentNullException.ThrowIfNull(context);

        // Exactly one call. A retry loop here would re-run the whole pipeline against
        // a chart the first attempt already partly wrote, which is how a transient
        // COM refusal becomes a corrupted sheet. The user refreshes again instead.
        GanttRefreshOutcome outcome = orchestrator.Refresh(context);
        if (outcome.Succeeded)
        {
            return;
        }

        CommandBoundary.SafePresent(presenter, outcome.Message ?? "The chart could not be refreshed.");
    }

    /// <summary>
    /// Records how long the work AFTER the refresh pipeline took, in milliseconds.
    /// </summary>
    /// <param name="since">The <see cref="Stopwatch"/> timestamp taken when the pipeline returned.</param>
    /// <remarks>
    /// The click-to-plot time the user feels also includes the ribbon invalidation, the
    /// warning and status presentation, and the state restore that follow the pipeline.
    /// Those sit outside the pipeline's own <c>gantt.refresh result</c> line, so without
    /// this figure they are invisible and every later optimisation is attributed to the
    /// pipeline whether or not it belongs there. The sink degrades internally and never
    /// throws, so this cannot abort a refresh that has already succeeded.
    /// </remarks>
    private static void TracePostPass(long since) =>
        CommandBoundary.Instance.WriteTechnicalRecord(string.Create(
            CultureInfo.InvariantCulture,
            $"gantt.refresh post ms={Stopwatch.GetElapsedTime(since).TotalMilliseconds:0.#}"));

    /// <summary>
    /// Splits the post-pipeline work into the ribbon-state writes and the tab restore.
    /// </summary>
    /// <param name="since">The timestamp taken when the pipeline returned.</param>
    /// <param name="ribbonStarted">The timestamp taken before the first ribbon write.</param>
    /// <param name="tabsStarted">The timestamp taken before the tab restore.</param>
    /// <remarks>
    /// The owner's 18:23 and 18:4x traces put `post` at 17-50 ms per pass, and it is the last
    /// unmeasured term inside the command: the ribbon state work and the tab restore are the only
    /// two things there, and a single figure could not say which one to attack. Neither is render
    /// work, so neither can be found in the pipeline's own phases.
    /// </remarks>
    private static void TracePostSteps(long since, long ribbonStarted, long tabsStarted) =>
        CommandBoundary.Instance.WriteTechnicalRecord(string.Create(
            CultureInfo.InvariantCulture,
            $"gantt.refresh post-steps ms=state={Stopwatch.GetElapsedTime(since, ribbonStarted).TotalMilliseconds:0.#} tabs={Stopwatch.GetElapsedTime(ribbonStarted, tabsStarted).TotalMilliseconds:0.#}"));

    // CA2000: the scope is handed to the orchestrator, which OWNS it and disposes it
    // in a `using` on every path (R4.8A D8). The analyzer cannot see ownership
    // transfer through a constructor, so the disposal it asks for here would be a
    // second, redundant one - and a scope disposed before the refresh ran would
    // restore nothing, which is the opposite of what is wanted.
#pragma warning disable CA2000
    /// <param name="application">The Excel application object.</param>
    /// <param name="useDeltaCache">Whether this scheduled refresh may skip unchanged payload writes.</param>
    /// <param name="repairColumnClassification">
    /// Whether this pass re-asserts the managed columns' hidden/locked state. False for a scheduled
    /// pass, which leaves that repair to the explicit Refresh (owner ruling 2026-11-20).
    /// </param>
    /// <param name="context">
    /// The chart the pass renders, carried as a value. It is handed to the shape writer so the
    /// reconciliation targets that chart's sheet.
    /// </param>
    private static GanttRefreshOrchestrator CreateLiveOrchestrator(
        object? application,
        bool useDeltaCache,
        bool repairColumnClassification,
        ChartContext context)
    {
        // One sink for the refresh's delta/geometry decisions and the row-structure
        // writes in the same run. It goes to the rolling log, which degrades internally
        // and never throws, so a logging failure cannot abort a refresh.
        Action<string> trace = CommandBoundary.Instance.WriteTechnicalRecord;

        // Constructed once and shared: the arming policy locks the owned shapes through the same
        // writer the reconciliation uses (ADR-0055), so both must see the same guard and the same
        // trace sink.
        ExcelShapeWriter shapeWriter = CreateLiveShapeWriter(application, trace, context.Chart);

        return new GanttRefreshOrchestrator(
            new GanttRefreshDependencies(
                new ExcelGanttTableReader(application),
                // The same sink the pass already uses: a configuration refusal now
                // records its table and counts, not just the reason.
                new ExcelConfigCatalogueReader(application, trace),
                new ExcelWorksheetProtectionGuard(application),
                new ExcelPanelGridMeasurement(application, trace),
                new ExcelDurationWriter(application),
                new ExcelRowHeightNormaliser(application, trace: trace),
                new ExcelOutlineGroupWriter(application, trace: trace),

                // The text-metrics seam is a real host dependency: Core never measures,
                // so something must. This is now the FONT-BACKED implementation:
                // AptosTextMetrics reads the real advances of the typography families
                // (Aptos / Aptos Narrow, Regular and Bold), which a live Excel probe
                // measured against the previous flat 4pt-per-character table and found
                // wrong in BOTH directions -- 44 percent too small for 'W' and 105
                // percent too large for 'i'. The small end is what clipped labels,
                // because the shape writer writes AutoSize = msoAutoSizeNone and the
                // host cannot recover the difference. The advances are read from the
                // font binaries by scripts/gen-font-advances.py and committed as data,
                // so the measurement stays deterministic and Office-free.
                new ExcelSceneBuildRequestFactory(new AptosTextMetrics()),
                shapeWriter),
            new GanttRefreshOptions(
                // R4.8A D2's two remaining preflight steps, supplied here so the
                // orchestrator runs them. Both are optional in the options record, which is
                // what keeps this additive: a caller that omits them gets the pipeline
                // exactly as it behaved before this row.
                new ExcelColumnPresentationRestorer(application),
                new ExcelGanttRowIdentityRepairer(application),

                // ADR-0020's five-setting scope. It is a single object owned by the
                // orchestrator, which disposes it on every path; constructing one per
                // operation would capture-and-restore the same setting several times and
                // restore the wrong value. The technical-record sink is wired here so a
                // host that refuses one of the five writes (ADR-0020: every member is
                // best-effort) is recorded to the log instead of leaving the degradation
                // silent; a null sink was the previous behaviour.
                new ExcelApplicationStateScope(application, CommandBoundary.Instance.WriteTechnicalRecord),

                // The StyleKey column is engine-owned: every Refresh brings column K
                // into line with each row's current Type, so the writer is part of the
                // live composition, not an optional extra.
                new ExcelStyleKeyWriter(application),

                // The row/cell fill highlighter replaces the cell-notes reporter
                // (ExcelGanttValidationReporter). Fills are cosmetic Interior.ColorIndex
                // writes — no SpecialCells scan, no per-cell Comment read, and no stale
                // note left behind when a row is corrected.
                new ExcelRowWarningHighlighter(application),

                // R5.1/R5.23: heal type-dependent engine-hidden columns on Type change so
                // switching entity type does not leave stale values the validator
                // rejects. Runs after identity repair and before validation, so the one
                // line a replaced style key emits is the only report validation can no
                // longer give.
                new ExcelTypeChangeNormaliser(application, trace: trace),
                ShapeDeltaCache: _shapeDeltaCache,
                UseDeltaCache: useDeltaCache,
                Trace: trace,

                // ADR-0055: the refresh arms the add-in's own protection (release -> lock -> record) and
                // claims ownership only of protection this session applied. Both the ownership flag and
                // the arming memory are session state, because a new orchestrator is built for every
                // pass; the caller's release window re-applies the protection when the writes finish.
                ProtectionOwnership: _protectionOwnership,
                ProtectionArming: new WorksheetProtectionArming(
                    // The arming path protects too, so it carries the same diagnostic sink: an arm
                    // that greys the symbols out must be visible in the log, not only a window close.
                    new ExcelWorksheetProtectionPort(application, trace),
                    shapeWriter,
                    _protectionArming,
                    trace),
                RepairColumnClassification: repairColumnClassification,
                // R9.2: the live pass names its read/validate/scene/shapes phases on the same
                // boundary whose ribbon-callback stage wraps the command.
                StageScope: EnterStage));
    }

    /// <summary>Enters one closed-table refresh stage on the session boundary (R9.2).</summary>
    /// <param name="stage">The code-owned stage token.</param>
    /// <returns>The scope to dispose with <c>using</c>.</returns>
    private static IDisposable EnterStage(string stage) =>
        CommandBoundary.Instance.EnterStage(stage);
#pragma warning restore CA2000

    /// <summary>
    /// Builds the live shape writer with batch template reuse enabled.
    /// </summary>
    /// <param name="application">The Excel application object.</param>
    /// <param name="trace">The non-null diagnostic sink.</param>
    /// <param name="chart">
    /// The chart whose sheet the writer mutates, or <see langword="null"/> for the first chart.
    /// </param>
    /// <returns>The writer the live reconciliation uses.</returns>
    /// <remarks>
    /// A shape whose appearance matches an earlier shape in the same reconcile batch is
    /// created by duplicating that template and writing only its geometry, content, and
    /// identity. The staging writer has used this flag since R6.8; enabling it on the live
    /// path removes the per-shape style block from every create-heavy refresh. The measured
    /// per-shape costs are 2.3 ms (rectangle) and 8.6 ms (text box) against 24.9 / 34.6 ms
    /// to create them, and a host that refuses the duplicate falls back to a normal create.
    /// </remarks>
    internal static ExcelShapeWriter CreateLiveShapeWriter(
        object? application,
        Action<string> trace,
        GanttChartRef? chart = null)
    {
        ArgumentNullException.ThrowIfNull(trace);
        return new ExcelShapeWriter(
            application,
            new ExcelWorksheetProtectionGuard(application),
            trace,
            reuseTemplates: true,
            chart: chart);
    }
}
