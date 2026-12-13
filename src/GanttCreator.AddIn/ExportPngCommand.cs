using System.Diagnostics;
using System.Diagnostics.CodeAnalysis;
using System.Globalization;
using GanttCreator.Core;
using GanttCreator.Core.Operations;
using GanttCreator.Core.Scene;
using GanttCreator.Office;
using GanttCreator.Raster;

namespace GanttCreator.AddIn;

/// <summary>Renders a scene to a pixel surface (the R8.4 entry, injectable for tests).</summary>
/// <param name="scene">The immutable scene to draw.</param>
/// <param name="dimensions">The validated pixel dimensions.</param>
/// <param name="background">The explicit canvas background.</param>
/// <returns>The owned pixel result.</returns>
internal delegate RasterRenderResult PngRender(
    GanttScene scene,
    PixelDimensions dimensions,
    RasterBackground background);

/// <summary>Encodes a rendered raster as PNG bytes (the R8.5 entry, injectable for tests).</summary>
/// <param name="result">The rendered pixel result.</param>
/// <returns>The encoded bytes with their dimensions.</returns>
internal delegate PngExportBytes PngEncode(RasterRenderResult result);

/// <summary>Writes and validates the bytes atomically (the R8.6 entry, injectable for tests).</summary>
/// <param name="png">The encoded bytes.</param>
/// <param name="targetPath">The chosen file path.</param>
/// <returns>The write outcome; success only after the writer re-read and validated the file.</returns>
internal delegate PngWriteOutcome PngWrite(PngExportBytes png, string targetPath);

/// <summary>Encodes under the export's cancellation/deadline budget (R9.1).</summary>
/// <param name="result">The rendered pixel result.</param>
/// <param name="budget">The export's budget.</param>
/// <returns>The encoded bytes with their dimensions.</returns>
internal delegate PngExportBytes PngEncodeBudgeted(RasterRenderResult result, OperationBudget budget);

/// <summary>Writes under the export's cancellation/deadline budget (R9.1).</summary>
/// <param name="png">The encoded bytes.</param>
/// <param name="targetPath">The chosen file path.</param>
/// <param name="budget">The export's budget.</param>
/// <returns>The write outcome.</returns>
internal delegate PngWriteOutcome PngWriteBudgeted(
    PngExportBytes png,
    string targetPath,
    OperationBudget budget);

/// <summary>
/// The one host-thread hop the chunked export uses to return to Excel's message
/// loop between chunks (R9.1).
/// </summary>
internal interface IExportContinuation
{
    /// <summary>Runs or posts the next continuation.</summary>
    /// <param name="continuation">The next chunk or the terminal stage.</param>
    void Post(Action continuation);
}

/// <summary>Runs every continuation immediately, for the synchronous test path (R9.1).</summary>
internal sealed class InlineContinuation : IExportContinuation
{
    /// <inheritdoc />
    public void Post(Action continuation)
    {
        ArgumentNullException.ThrowIfNull(continuation);
        continuation();
    }
}

/// <summary>Posts every continuation to Excel's main STA (R9.1).</summary>
internal sealed class HostMacroContinuation : IExportContinuation
{
    /// <inheritdoc />
    public void Post(Action continuation)
    {
        ArgumentNullException.ThrowIfNull(continuation);
        ExcelDna.Integration.ExcelAsyncUtil.QueueAsMacro(
            new ExcelDna.Integration.ExcelAction(continuation));
    }
}

/// <summary>
/// The modeless progress affordance a chunked export shows: one Cancel flag and
/// a show/close lifecycle (R9.1).
/// </summary>
internal interface IExportProgressView
{
    /// <summary>Gets whether the user pressed Cancel.</summary>
    bool CancelRequested { get; }

    /// <summary>Shows the affordance without blocking the caller.</summary>
    void Show();

    /// <summary>
    /// Forces an immediate repaint. The command calls this after showing the
    /// form and at the start of every chunk, because the STA otherwise stays
    /// inside long render/encode steps and the client area is erased but
    /// never repainted.
    /// </summary>
    void Refresh();

    /// <summary>Names the current stage on the affordance.</summary>
    /// <param name="message">The one-line stage sentence.</param>
    void SetStage(string message);

    /// <summary>Closes the affordance; safe on every terminal arm.</summary>
    void Close();
}

/// <summary>Why the PNG export produced no image (R8.8).</summary>
/// <remarks>
/// Every member is a typed, expected outcome rather than an exception; the construction
/// members exist so a dependency the command cannot run without is reported, never
/// dereferenced. A user-cancelled dialog is <em>not</em> a refusal: it is the silent
/// <see cref="ExportPngOutcome.Cancelled"/> state.
/// </remarks>
internal enum ExportPngRefusal
{
    /// <summary>No command request was supplied.</summary>
    NullRequest = 0,

    /// <summary>No shared pre-flight request was supplied.</summary>
    MissingPreflight = 1,

    /// <summary>No clipboard port was supplied for a clipboard export.</summary>
    MissingClipboard = 2,

    /// <summary>No save-file dialog port was supplied for a file export.</summary>
    MissingDialog = 3,

    /// <summary>No render seam was supplied.</summary>
    MissingRender = 4,

    /// <summary>No encode seam was supplied.</summary>
    MissingEncode = 5,

    /// <summary>No write seam was supplied.</summary>
    MissingWrite = 6,

    /// <summary>The table could not be read, so no image was produced.</summary>
    TableReadRefused = 7,

    /// <summary>The workbook configuration could not be read, so no image was produced.</summary>
    ConfigReadRefused = 8,

    /// <summary>The live panel grid could not be measured, so no image was produced.</summary>
    MeasurementRefused = 9,

    /// <summary>The export scene request was refused, so no image was produced.</summary>
    ExportRequestRefused = 10,

    /// <summary>The export bounds or scene were refused, so no image was produced.</summary>
    BoundsRefused = 11,

    /// <summary>The composition's bounds convert to pixels beyond the safety limits.</summary>
    DimensionsRefused = 12,

    /// <summary>The render refused (a pinned font could not be loaded).</summary>
    RenderRefused = 13,

    /// <summary>The atomic write or its post-write validation refused.</summary>
    WriteRefused = 14,

    /// <summary>The clipboard placement or its format verification refused.</summary>
    ClipboardRefused = 15,

    /// <summary>
    /// An unexpected exception in a posted continuation was contained by the command
    /// boundary; the boundary already presented the one dialog.
    /// </summary>
    UnexpectedFailure = 16,

    /// <summary>Another PNG export is already running; this invocation was refused (CR07a).</summary>
    AlreadyRunning = 17,
}

/// <summary>The typed result of one PNG export run (R8.8).</summary>
/// <param name="Succeeded">Whether the image was delivered and verified.</param>
/// <param name="Cancelled">Whether the user cancelled the save dialog; nothing was written.</param>
/// <param name="DeliveredToClipboard">Whether the delivered image went to the clipboard.</param>
/// <param name="WrittenPath">The written path on a file success, or null.</param>
/// <param name="Dimensions">The exported pixel dimensions on success, or the default.</param>
/// <param name="DroppedRowCount">
/// How many body rows carried a blocking validation error and were left out of the export,
/// or zero when nothing was dropped.
/// </param>
/// <param name="Refusal">The typed refusal, or <see langword="null"/> on success or cancellation.</param>
/// <param name="Message">The success sentence, the one actionable refusal line, or empty on cancellation.</param>
internal sealed record ExportPngOutcome(
    bool Succeeded,
    bool Cancelled,
    bool DeliveredToClipboard,
    string? WrittenPath,
    PixelDimensions Dimensions,
    int DroppedRowCount,
    ExportPngRefusal? Refusal,
    string Message)
{
    /// <summary>
    /// Gets whether the export stopped because its deadline passed. Never set together with
    /// <see cref="Cancelled"/> or <see cref="Succeeded"/>.
    /// </summary>
    public bool TimedOut { get; init; }

    /// <summary>Creates the clipboard success outcome.</summary>
    /// <param name="dimensions">The exported pixel dimensions.</param>
    /// <param name="droppedRows">The blocking-error row count left out of the export.</param>
    /// <param name="message">The success sentence.</param>
    /// <returns>The success outcome.</returns>
    internal static ExportPngOutcome OkClipboard(
        PixelDimensions dimensions,
        int droppedRows,
        string message) =>
        new(true, false, true, null, dimensions, droppedRows, null, message);

    /// <summary>Creates the file success outcome.</summary>
    /// <param name="writtenPath">The path the validated file was written to.</param>
    /// <param name="dimensions">The exported pixel dimensions.</param>
    /// <param name="droppedRows">The blocking-error row count left out of the export.</param>
    /// <param name="message">The success sentence.</param>
    /// <returns>The success outcome.</returns>
    internal static ExportPngOutcome OkFile(
        string writtenPath,
        PixelDimensions dimensions,
        int droppedRows,
        string message) =>
        new(true, false, false, writtenPath, dimensions, droppedRows, null, message);

    /// <summary>Creates the silent cancellation outcome: nothing was written, nothing is presented.</summary>
    /// <param name="droppedRows">The blocking-error row count the pre-flight had already counted.</param>
    /// <returns>The cancellation outcome.</returns>
    internal static ExportPngOutcome CancelledOutcome(int droppedRows) =>
        new(false, true, false, null, default, droppedRows, null, string.Empty);

    /// <summary>Creates the deadline outcome: nothing was written, and the deadline line is presented.</summary>
    /// <param name="droppedRows">The blocking-error row count the pre-flight had already counted.</param>
    /// <returns>The timed-out outcome.</returns>
    internal static ExportPngOutcome TimedOutOutcome(int droppedRows) =>
        new(
            false,
            false,
            false,
            null,
            default,
            droppedRows,
            null,
            "The export took too long and stopped before anything was saved.")
        {
            TimedOut = true,
        };

    /// <summary>Creates a refusal outcome.</summary>
    /// <param name="refusal">The typed refusal.</param>
    /// <param name="message">The one actionable line.</param>
    /// <param name="droppedRows">The blocking-error row count, when known.</param>
    /// <returns>The refusal outcome.</returns>
    internal static ExportPngOutcome Refuse(
        ExportPngRefusal refusal,
        string message,
        int droppedRows = 0) =>
        new(false, false, false, null, default, droppedRows, refusal, message);
}

/// <summary>The inputs one PNG export run consumes (R8.8).</summary>
/// <param name="Preflight">
/// The shared pre-flight request (table reader, configuration reader, grid measurement,
/// export request factory, bounds resolver). Required.
/// </param>
/// <param name="Target">Where the image is delivered. Defaults to the clipboard (D8).</param>
/// <param name="ChartRenderCurrent">
/// Whether the workbook has rendered since it was opened (D10). When false the command runs
/// <paramref name="EnsureCurrent"/> before the pre-flight.
/// </param>
/// <param name="EnsureCurrent">
/// The freshness step: the existing silent refresh entry, or null when the caller has already
/// guaranteed freshness (tests). Never a second refresh implementation.
/// </param>
/// <param name="Dialog">The save-file dialog port. Required for the file target.</param>
/// <param name="Clipboard">The clipboard placement port. Required for the clipboard target.</param>
/// <param name="InitialDirectory">
/// The save dialog's initial folder (D9): the remembered folder, else the workbook's, else null.
/// </param>
/// <param name="PersistFolder">
/// Receives the chosen folder after a successful file write, or null to persist nothing.
/// </param>
/// <param name="Render">The render entry. Required.</param>
/// <param name="Encode">The encode entry. Required.</param>
/// <param name="Write">The atomic write-and-validate entry. Required.</param>
/// <param name="TechnicalRecord">Receives the export records, or null to discard them.</param>
/// <param name="FontResolver">
/// The pinned-font resolver the compatibility gate consumes (R8.8 D10), or null for the
/// production pinned source. Injectable so a test drives every font arm host-free.
/// </param>
/// <param name="FallbackFontResolver">
/// The system fallback resolver the gate consumes when the pinned set itself cannot load
/// (ADR-0070 D3 amendment), or null for the production fallback source. Injectable so a test
/// drives the fallback arm host-free.
/// </param>
/// <param name="EncodeBudgeted">
/// The budget-aware encode entry used by the chunked path; null selects
/// <see cref="PngExportEncoder.Encode(RasterRenderResult, OperationBudget?)"/>.
/// </param>
/// <param name="WriteBudgeted">
/// The budget-aware write entry used by the chunked path; null selects
/// <see cref="AtomicPngFileWriter.Write(PngExportBytes, string, PngWriteSeam?, OperationBudget?)"/>.
/// </param>
/// <param name="OnRenderChunk">
/// Test-only observer invoked with the 1-based chunk number inside the render stage before the
/// chunk draws; null in production. It exists so a host-free test can make chunk 2 fail without
/// a second render seam, exactly as <paramref name="EncodeBudgeted"/> lets a test fail encode.
/// </param>
internal sealed record ExportPngRequest(
    EditableExportPreflightRequest? Preflight,
    PngExportTarget Target,
    bool ChartRenderCurrent,
    Action? EnsureCurrent,
    ISaveFileDialogPort? Dialog,
    PngClipboardPlace? Clipboard,
    string? InitialDirectory,
    Action<string?>? PersistFolder,
    PngRender? Render,
    PngEncode? Encode,
    PngWrite? Write,
    Action<string>? TechnicalRecord = null,
    PngFontGate.FamilyResolver? FontResolver = null,
    PngFontGate.FamilyResolver? FallbackFontResolver = null,
    PngEncodeBudgeted? EncodeBudgeted = null,
    PngWriteBudgeted? WriteBudgeted = null,
    Action<int>? OnRenderChunk = null);

/// <summary>
/// R8.8: the Export PNG click. Ensures chart freshness when required, runs the shared
/// pre-flight, sizes the image from the fresh composition bounds at 300 DPI, then delivers to
/// the selected target — the clipboard by default, or a verified file whose folder is
/// remembered — reporting success only after the delivery was verified.
/// </summary>
/// <remarks>
/// <para>
/// <b>The order is the contract.</b> The freshness step precedes the pre-flight; every
/// input-dependent refusal (pre-flight, dimension budget) precedes the dialog; the dialog
/// precedes the render; the render precedes the write or the clipboard placement, and each
/// delivery verifies its own result. One stage machine (<c>RunCore</c>) owns that order for
/// both the synchronous test entry and the chunked live entry.
/// </para>
/// <para>
/// <b>The image is the chart's own size (owner ruling 2026-11-23).</b> The pixel dimensions
/// derive from the pre-flight's freshly resolved export-composition bounds in points, so the
/// PNG is what the user sees. There is no width input.
/// </para>
/// <para>
/// <b>Freshness is ensured, never demanded (D10).</b> A first export after opening runs the
/// existing silent refresh entry rather than asking the user to press Refresh. The entry is
/// the scheduled pass, which rebuilds the complete scene; its declined repairs are
/// presentation matters the explicit Refresh still owns, and the export's own stages stay
/// read-only.
/// </para>
/// <para>
/// <b>A scene-contract fault is not caught here.</b> <see cref="SceneRasterRenderer.Render"/>
/// throws <see cref="ArgumentException"/> when a text primitive carries no resolvable family
/// or size, which is a defect rather than a user state; it escapes to the ribbon
/// <see cref="CommandBoundary"/>'s generic arm, where every unexpected fault is contained.
/// A missing pinned font is an environment state and is presented as its own message.
/// </para>
/// </remarks>
internal static class ExportPngCommand
{
    /// <summary>The one actionable line used when a required dependency is absent.</summary>
    internal const string ConstructionMessage =
        "The export could not start. Try again, or run Refresh chart if the problem persists.";

    /// <summary>The file name the save dialog is pre-filled with.</summary>
    internal const string SuggestedFileName = "gantt.png";

    /// <summary>The number of scene primitives one posted continuation paints (R9.1).</summary>
    internal const int PngChunkPrimitives = 64;

    /// <summary>The per-export deadline for the chunked render, encode, and write (R9.1).</summary>
    internal static readonly TimeSpan ExportPngDeadline = TimeSpan.FromMinutes(5);

    /// <summary>
    /// Single-active-export guard (CR07a): 1 while a chunked export is in flight. The ribbon
    /// gate (<c>Mode == Ready</c> plus an active Gantt sheet) does not disable Export PNG
    /// while the modeless progress form is open, so re-entry is reachable and refused here.
    /// </summary>
    private static int _activeExport;

    /// <summary>
    /// Builds the CR04 origin-bound folder-persist delegate (proof point 4): the returned
    /// delegate proves, in the same STA turn it is invoked, that the workbook generation is
    /// unchanged and the origin chart is still the active chart by identity, and only then
    /// persists. A failed proof traces the skip and writes nothing — never a fallback
    /// workbook. The probes are injected so the decision is host-free testable (D2); the
    /// live wiring passes the session generation and the COM active-chart resolution.
    /// </summary>
    /// <param name="originGeneration">The workbook generation captured at export origin.</param>
    /// <param name="chart">The chart the export started from.</param>
    /// <param name="currentGeneration">Reads the session workbook generation at delivery.</param>
    /// <param name="resolveActiveChart">Resolves the active chart at delivery, or <see langword="null"/>.</param>
    /// <param name="persist">The folder write, invoked only on a proven origin.</param>
    /// <param name="trace">The technical-record sink for the skip trace.</param>
    /// <returns>The origin-bound persist delegate.</returns>
    internal static Action<string?> CreateOriginBoundPersistFolder(
        int originGeneration,
        GanttChartRef chart,
        Func<int> currentGeneration,
        Func<GanttChartRef?> resolveActiveChart,
        Action<string?> persist,
        Action<string> trace)
    {
        ArgumentNullException.ThrowIfNull(chart);
        ArgumentNullException.ThrowIfNull(currentGeneration);
        ArgumentNullException.ThrowIfNull(resolveActiveChart);
        ArgumentNullException.ThrowIfNull(persist);
        ArgumentNullException.ThrowIfNull(trace);

        return folder =>
        {
            bool originCurrent = currentGeneration() == originGeneration
                && resolveActiveChart()?.Id.Equals(chart.Id) == true;
            if (!originCurrent)
            {
                trace("gantt.export png persist skipped reason=workbook-changed");
                return;
            }

            persist(folder);
        };
    }

    /// <summary>
    /// Runs the live PNG export in the current Excel session: wires the production seams for
    /// the persisted target, starts the chunked driver, and restores the add-in tab.
    /// </summary>
    internal static void RunForExcel()
    {
        object? application = ExcelDna.Integration.ExcelDnaUtil.Application;

        // ADR-0078 D4: an export acts on the chart the user is looking at. Without this the
        // preflight read the workbook's first table, the first chart's globals and the first
        // chart's panel, so a duplicate exported chart 1 (owner report 2026-11-30).
        if (!RefreshSheetCommand.TryResolveCommandChart(
                application, CommandErrorDialog.Show, out GanttChartRef? resolvedChart)
            || resolvedChart is null)
        {
            return;
        }

        GanttChartRef chart = resolvedChart;

        // CR04 proof point (4): capture the workbook generation at origin. The persist
        // delegate below proves it unchanged (and the origin chart still active, by
        // identity) in the same STA turn as the write — no async gap, no fallback workbook.
        int originGeneration = RibbonStateService.Instance.WorkbookGeneration;

        Action<string?> persistFolder = CreateOriginBoundPersistFolder(
            originGeneration,
            chart,
            () => RibbonStateService.Instance.WorkbookGeneration,
            () => RefreshSheetCommand.ResolveActiveChart(application),
            RibbonStateService.Instance.PersistPngExportFolder,
            CommandBoundary.Instance.WriteTechnicalRecord);

        Action<string> trace = CommandBoundary.Instance.WriteTechnicalRecord;

        // D9-5: the status bar is the non-modal channel; a user who hid it gets the dialog.
        Action<string> successPresenter = CopyEditableCommand.SelectSuccessPresenter(
            RibbonStateService.Instance.IsStatusBarVisible(),
            RibbonStatusBar.Warn,
            CommandErrorDialog.Show);

        EditableExportPreflightRequest preflight = new(
            ExportPorts.TableReader(application, chart),
            ExportPorts.ConfigReader(application, chart),
            ExportPorts.Measurement(application, chart),
            EditableExportRequest.Create,
            ExportBoundsResolver.TryResolve,
            trace);

        // The freshness pass refreshes the chart being exported, never the first one.
        void EnsureChartCurrent()
        {
            RefreshSheetCommand.RunSilentForChart(chart);
        }

        ExportPngRequest request = new(
            preflight,
            PngExportPreferences.Shared.Target,
            RibbonStateService.Instance.ChartRenderCurrent,
            EnsureChartCurrent,
            new WindowsSaveFileDialogPort(),
            new WindowsPngClipboardPort().Place,
            RibbonStateService.Instance.ResolvePngExportInitialFolder(),
            persistFolder,
            RenderLive,
            EncodeLive,
            WriteLive,
            trace);

        RunChunked(
            request,
            new HostMacroContinuation(),
            outcome => PresentOutcome(outcome, successPresenter, CommandErrorDialog.Show));

        RibbonStateService.Instance.ActivateGanttTab();
    }

    /// <summary>Runs one PNG export pipeline synchronously and presents its one-line result.</summary>
    /// <param name="request">The run's inputs; see <see cref="ExportPngRequest"/>.</param>
    /// <param name="successPresenter">Receives the success sentence.</param>
    /// <param name="failurePresenter">Receives the refusal sentence.</param>
    /// <param name="boundary">
    /// The boundary that owns the stage scopes, or null for the host-free path. Production
    /// uses <see cref="CommandBoundary.Instance"/> through <see cref="RunChunked"/>.
    /// </param>
    /// <returns>The typed outcome; the presenters are the only side effect.</returns>
    internal static ExportPngOutcome Run(
        ExportPngRequest? request,
        Action<string> successPresenter,
        Action<string> failurePresenter,
        CommandBoundary? boundary = null)
    {
        ArgumentNullException.ThrowIfNull(successPresenter);
        ArgumentNullException.ThrowIfNull(failurePresenter);

        ExportPngOutcome? outcome = null;
        RunCore(
            request,
            new InlineContinuation(),
            result =>
            {
                outcome = result;
                PresentOutcome(result, successPresenter, failurePresenter);
            },
            progressViewFactory: null,
            chunked: false,
            boundary,
            timeProvider: null);
        return outcome!;
    }

    /// <summary>
    /// Runs one PNG export as a chain of host-posted continuations (R9.1): the pre-flight and
    /// the dialog stay synchronous, then each continuation paints one chunk and posts the next,
    /// so Excel's message loop runs between chunks and the modeless Cancel stays responsive.
    /// </summary>
    /// <param name="request">The run's inputs; see <see cref="ExportPngRequest"/>.</param>
    /// <param name="continuation">The host hop; <see cref="InlineContinuation"/> for tests.</param>
    /// <param name="completed">Receives the one typed outcome on every terminal arm.</param>
    /// <param name="progressViewFactory">
    /// Creates the modeless progress view; null selects <see cref="ExportProgressForm"/>. A test
    /// injects a recording view so the shown/closed lifecycle is asserted host-free.
    /// </param>
    /// <param name="boundary">
    /// The command boundary that receives an unexpected continuation exception exactly once;
    /// null selects <see cref="CommandBoundary.Instance"/>. Injectable for the same reason.
    /// </param>
    /// <param name="clock">
    /// The clock the export budget reads; null selects <see cref="TimeProvider.System"/>.
    /// Injectable so the deadline arm is proved without waiting five minutes.
    /// </param>
    internal static void RunChunked(
        ExportPngRequest? request,
        IExportContinuation continuation,
        Action<ExportPngOutcome> completed,
        Func<IExportProgressView>? progressViewFactory = null,
        CommandBoundary? boundary = null,
        TimeProvider? clock = null)
    {
        ArgumentNullException.ThrowIfNull(continuation);
        ArgumentNullException.ThrowIfNull(completed);

        try
        {
            RunCore(
                request,
                continuation,
                completed,
                progressViewFactory ?? (static () => new ExportProgressForm()),
                chunked: true,
                boundary ?? CommandBoundary.Instance,
                timeProvider: clock);
        }
        catch
        {
            // CR07a: an exception escaping the synchronous head of RunCore must not leave
            // the single-active guard held forever. Complete() already released it on every
            // terminal arm that ran, so clearing here is idempotent on those paths.
            Volatile.Write(ref _activeExport, 0);
            throw;
        }
    }

    /// <summary>
    /// The one stage machine. Every entry point runs this order exactly once; the render stage
    /// is either the injected synchronous seams (<paramref name="chunked"/> false) or the
    /// resumable session (<paramref name="chunked"/> true).
    /// </summary>
    private static void RunCore(
        ExportPngRequest? request,
        IExportContinuation continuation,
        Action<ExportPngOutcome> completed,
        Func<IExportProgressView>? progressViewFactory,
        bool chunked,
        CommandBoundary? boundary,
        TimeProvider? timeProvider)
    {
        ArgumentNullException.ThrowIfNull(continuation);
        ArgumentNullException.ThrowIfNull(completed);

        // CR07a: one chunked export at a time. The synchronous path blocks its caller, so
        // re-entry is only reachable chunked, while the modeless progress form is open.
        bool guardHeld = false;
        if (chunked)
        {
            guardHeld = Interlocked.Exchange(ref _activeExport, 1) == 0;
            if (!guardHeld)
            {
                completed(ExportPngOutcome.Refuse(
                    ExportPngRefusal.AlreadyRunning,
                    "A PNG export is already running. Wait for it to finish, then export again."));
                return;
            }
        }

        IExportProgressView? progressView = null;
        int droppedRows = 0;

        void Complete(ExportPngOutcome outcome)
        {
            if (guardHeld)
            {
                guardHeld = false;
                Volatile.Write(ref _activeExport, 0);
            }

            if (progressView is not null)
            {
                try
                {
                    progressView.Close();
                }
                catch (InvalidOperationException)
                {
                    // The host already tore or disposed the window down; the outcome stands.
                }
            }

            completed(outcome);
        }

        void Fail(ExportPngOutcome outcome)
        {
            Complete(outcome with { DroppedRowCount = droppedRows });
        }

        if (request is null)
        {
            Complete(ExportPngOutcome.Refuse(ExportPngRefusal.NullRequest, ConstructionMessage));
            return;
        }

        ExportPngRequest runRequest = request;

        // Construction members first, so a missing dependency is reported, never dereferenced.
        if (runRequest.Preflight is not { } preflightRequest)
        {
            Complete(ExportPngOutcome.Refuse(ExportPngRefusal.MissingPreflight, ConstructionMessage));
            return;
        }

        if (runRequest.Render is not { } render)
        {
            Complete(ExportPngOutcome.Refuse(ExportPngRefusal.MissingRender, ConstructionMessage));
            return;
        }

        if (runRequest.Encode is not { } encode)
        {
            Complete(ExportPngOutcome.Refuse(ExportPngRefusal.MissingEncode, ConstructionMessage));
            return;
        }

        if (runRequest.Write is not { } write)
        {
            Complete(ExportPngOutcome.Refuse(ExportPngRefusal.MissingWrite, ConstructionMessage));
            return;
        }

        ISaveFileDialogPort? fileDialog = runRequest.Dialog;
        if (runRequest.Target == PngExportTarget.File && fileDialog is null)
        {
            Complete(ExportPngOutcome.Refuse(ExportPngRefusal.MissingDialog, ConstructionMessage));
            return;
        }

        PngClipboardPlace? clipboard = runRequest.Clipboard;
        if (runRequest.Target == PngExportTarget.Clipboard && clipboard is null)
        {
            Complete(ExportPngOutcome.Refuse(ExportPngRefusal.MissingClipboard, ConstructionMessage));
            return;
        }

        long started = Stopwatch.GetTimestamp();
        CommandBoundary? stageBoundary = boundary;

        // Stage 0 — freshness (D10): only when the workbook has not rendered since it opened.
        // It runs OUTSIDE the preflight scope because it is a refresh pass with its own
        // refresh.* stages; inside the scope its nested stages would be the ones LastStage
        // records, so a later preflight failure would name a refresh phase (R9.2).
        if (!runRequest.ChartRenderCurrent)
        {
            runRequest.EnsureCurrent?.Invoke();
        }

        PixelDimensions dimensions = default;
        string? path = null;
        string substitutionNote = string.Empty;
        GanttScene scene;
        RasterBackground background;
        OperationBudget budget;
        PngEncodeBudgeted encodeBudgeted;
        PngWriteBudgeted writeBudgeted;

        // Stage 1 — the shared pre-flight, unchanged (D5), and every gate that precedes the
        // expensive render (dimensions, font compatibility, the dialog). The scope is held for
        // the whole phase, so a failure here records export.preflight.
        using (stageBoundary?.EnterStage("export.preflight"))
        {
            EditableExportPreflightOutcome preflight = EditableExportPreflight.Run(preflightRequest);
            if (!preflight.Succeeded || preflight.Preparation is not { } preparation)
            {
                // The export names the configuration reader's own reason, so a schema-change
                // refusal (RowCountMismatch, a moved catalogue hash) is diagnosable from the log
                // rather than only from the refresh line that preceded it (live 2026-11-24).
                if (preflight.ConfigRefusal is { } configRefusal)
                {
                    runRequest.TechnicalRecord?.Invoke(string.Create(
                        CultureInfo.InvariantCulture,
                        $"gantt.export config refused={configRefusal}"));
                }

                Complete(ExportPngOutcome.Refuse(
                    TranslatePreflightRefusal(preflight.Refusal),
                    DescribePreflightRefusal(preflight),
                    preflight.DroppedRowCount));
                return;
            }

            droppedRows = preflight.DroppedRowCount;

            ExportBoundsOutcome resolution = preparation.Resolution;
            if (resolution.Scene is not { } resolvedScene || resolution.Bounds is not { } bounds)
            {
                // The pre-flight's guard already refused this state, so the arm is unreachable;
                // it is still named rather than dereferenced.
                Complete(ExportPngOutcome.Refuse(
                    ExportPngRefusal.BoundsRefused,
                    "The chart could not be measured for export, so no PNG was produced.",
                    droppedRows));
                return;
            }

            scene = resolvedScene;

            // Stage 2 — pixel dimensions from the FRESH composition bounds at 300 DPI (D7).
            try
            {
                dimensions = ExportSize.ToPixelsFromPoints(bounds.Bounds.Width, bounds.Bounds.Height);
            }
            catch (ArgumentOutOfRangeException ex)
            {
                Complete(ExportPngOutcome.Refuse(
                    ExportPngRefusal.DimensionsRefused,
                    $"{TrimParameterSuffix(ex.Message)} Reduce the chart's size and export again.",
                    droppedRows));
                return;
            }

            // Diagnosis hook (live defect 2026-11-23): the raster renderer refuses a text
            // primitive whose style names no font family. The trace names the style keys and
            // families BEFORE the refusal, so a live export says which family the scene is
            // missing instead of only that one is missing.
            TraceTextFamilies(scene, runRequest.TechnicalRecord);

            // Stage 3 — font compatibility, identified before any target action (D10). A family
            // the engine cannot resolve is substituted with the pinned label family and the
            // substitution is reported; when the pinned set itself cannot load, the system
            // fallback family is substituted instead (ADR-0070 D3 amendment, 2026-12-13) —
            // never a whole-export refusal while a fallback face resolves.
            PngFontGate.FamilyResolver fontResolver = runRequest.FontResolver
                ?? (static (family, bold) => PinnedFontSource.Default.Resolve(family, bold));
            PngFontGate.FamilyResolver fallbackResolver = runRequest.FallbackFontResolver
                ?? (static (_, bold) => SystemFontFallbackSource.Default.Resolve(bold));
            PngFontGateResult gate = PngFontGate.Apply(
                scene, fontResolver, GanttCatalogues.LabelFontFamily, fallbackResolver);
            scene = gate.Scene;
            string substituteFamily = gate.SubstituteFamily ?? GanttCatalogues.LabelFontFamily;
            substitutionNote = gate.Substituted
                ? string.Create(
                    CultureInfo.InvariantCulture,
                    $" The chart font could not be rendered, so it was drawn with {substituteFamily}.")
                : string.Empty;
            if (gate.Substituted)
            {
                runRequest.TechnicalRecord?.Invoke(string.Create(
                    CultureInfo.InvariantCulture,
                    $"gantt.export font-fallback families={string.Join(",", gate.SubstitutedFamilies)} substituted={substituteFamily}"));
            }

            // Stage 3 — the dialog is the last gate before the expensive render, and a cancel
            // is silent: nothing is written and nothing is presented.
            if (runRequest.Target == PngExportTarget.File)
            {
                path = fileDialog!.PickPath(SuggestedFileName, runRequest.InitialDirectory);
                if (string.IsNullOrWhiteSpace(path))
                {
                    Complete(ExportPngOutcome.CancelledOutcome(droppedRows));
                    return;
                }
            }

            // The chunked path shows the modeless progress affordance; the synchronous test path
            // has no factory and shows nothing.
            if (progressViewFactory is not null)
            {
                IExportProgressView candidate = progressViewFactory();
                try
                {
                    candidate.Show();
                    // Force the first paint now: the session build and the first
                    // chunk run before Excel's loop can paint the client area.
                    candidate.Refresh();
                    progressView = candidate;
                }
                catch (InvalidOperationException ex)
                {
                    // No STA or no window host: the export proceeds without the affordance
                    // rather than refusing the image the user asked for.
                    RecordProgressUnavailable(runRequest.TechnicalRecord, ex);
                }
            }

            IExportProgressView? view = progressView;
            budget = new(
                ExportPngDeadline,
                timeProvider,
                cancelRequested: view is null ? null : () => view.CancelRequested);

            encodeBudgeted = runRequest.EncodeBudgeted
                ?? (static (result, operationBudget) => PngExportEncoder.Encode(result, operationBudget));
            writeBudgeted = runRequest.WriteBudgeted
                ?? (static (png, targetPath, operationBudget) =>
                    AtomicPngFileWriter.Write(png, targetPath, budget: operationBudget));

            background = ChartBackground(preparation.Settings);
        }

        // Stage 4 — deliver the complete encode, then verify the delivery's own result.
        void Deliver(PngExportBytes png)
        {
            if (runRequest.Target == PngExportTarget.File)
            {
                progressView?.SetStage("Saving the PNG...");
                PngWriteOutcome written;
                using (stageBoundary?.EnterStage("export.write"))
                {
                    written = chunked
                        ? writeBudgeted(png, path!, budget)
                        : write(png, path!);
                }

                if (!string.IsNullOrWhiteSpace(written.TechnicalRecord))
                {
                    runRequest.TechnicalRecord?.Invoke(written.TechnicalRecord);
                }

                if (!written.Succeeded)
                {
                    if (written.Refusal == PngWriteRefusal.Cancelled)
                    {
                        Complete(ExportPngOutcome.CancelledOutcome(droppedRows));
                        return;
                    }

                    if (written.Refusal == PngWriteRefusal.DeadlineExceeded)
                    {
                        Complete(ExportPngOutcome.TimedOutOutcome(droppedRows));
                        return;
                    }

                    Complete(ExportPngOutcome.Refuse(
                        ExportPngRefusal.WriteRefused,
                        written.ActionableMessage,
                        droppedRows));
                    return;
                }

                // D9: remember the folder only after a successful, validated write.
                runRequest.PersistFolder?.Invoke(Path.GetDirectoryName(path));

                string fileMessage = string.Create(
                    CultureInfo.InvariantCulture,
                    $"Exported {dimensions.PixelWidth} \u00d7 {dimensions.PixelHeight} px to {path}.")
                    + substitutionNote;
                runRequest.TechnicalRecord?.Invoke(string.Create(
                    CultureInfo.InvariantCulture,
                    $"gantt.export png target=file width={dimensions.PixelWidth} height={dimensions.PixelHeight} rows-dropped={droppedRows} ms={Stopwatch.GetElapsedTime(started).TotalMilliseconds:0.#}"));

                Complete(ExportPngOutcome.OkFile(path!, dimensions, droppedRows, fileMessage));
                return;
            }

            // Clipboard target (D8): place the complete encode and verify the formats read back.
            // The checkpoint honours a cancel pressed during the encode; without it
            // that cancel was silently ignored and success was reported.
            OperationCheckpointResult clipboardCheckpoint = budget.Checkpoint("png.clipboard.before");
            if (clipboardCheckpoint.ShouldAbort)
            {
                Complete(
                    clipboardCheckpoint.Decision == OperationCheckpointDecision.Cancelled
                        ? ExportPngOutcome.CancelledOutcome(droppedRows)
                        : ExportPngOutcome.TimedOutOutcome(droppedRows));
                return;
            }

            progressView?.SetStage("Copying the PNG to the clipboard...");
            PngClipboardOutcome placed;
            using (stageBoundary?.EnterStage("export.clipboard"))
            {
                placed = clipboard!(png);
            }

            if (!placed.Succeeded)
            {
                Complete(ExportPngOutcome.Refuse(
                    ExportPngRefusal.ClipboardRefused,
                    placed.Failure ?? "The PNG could not be copied to the clipboard.",
                    droppedRows));
                return;
            }

            string clipboardMessage = string.Create(
                CultureInfo.InvariantCulture,
                $"PNG copied to the clipboard ({dimensions.PixelWidth} \u00d7 {dimensions.PixelHeight} px).")
                + substitutionNote;
            runRequest.TechnicalRecord?.Invoke(string.Create(
                CultureInfo.InvariantCulture,
                $"gantt.export png target=clipboard width={dimensions.PixelWidth} height={dimensions.PixelHeight} rows-dropped={droppedRows} ms={Stopwatch.GetElapsedTime(started).TotalMilliseconds:0.#}"));

            Complete(ExportPngOutcome.OkClipboard(dimensions, droppedRows, clipboardMessage));
        }

        if (chunked)
        {
            StartChunkedRender(
                scene,
                dimensions,
                background,
                continuation,
                budget,
                encodeBudgeted,
                onEncoded: Deliver,
                onFailed: Fail,
                onRenderChunk: runRequest.OnRenderChunk,
                boundary: stageBoundary ?? CommandBoundary.Instance,
                progressView: progressView);
            return;
        }

        StartSynchronousRender(
            scene,
            dimensions,
            background,
            render,
            encode,
            onEncoded: Deliver,
            onFailed: Fail,
            boundary: stageBoundary);
    }

    /// <summary>Runs the injected render and encode seams in one synchronous call.</summary>
    private static void StartSynchronousRender(
        GanttScene scene,
        PixelDimensions dimensions,
        RasterBackground background,
        PngRender render,
        PngEncode encode,
        Action<PngExportBytes> onEncoded,
        Action<ExportPngOutcome> onFailed,
        CommandBoundary? boundary)
    {
        PngExportBytes png;
        try
        {
            RasterRenderResult rendered;
            using (boundary?.EnterStage("export.render"))
            {
                rendered = render(scene, dimensions, background);
            }

            using (rendered)
            {
                using (boundary?.EnterStage("export.encode"))
                {
                    png = encode(rendered);
                }
            }
        }
        catch (PinnedFontException ex)
        {
            onFailed(ExportPngOutcome.Refuse(ExportPngRefusal.RenderRefused, ex.Message));
            return;
        }

        onEncoded(png);
    }

    /// <summary>
    /// Starts the resumable render: one continuation per 64-primitive chunk, each posted
    /// through the host so Excel's message loop runs between chunks (R9.1).
    /// </summary>
    [SuppressMessage(
        "Reliability",
        "CA2000:Dispose objects before losing scope",
        Justification = "The session is owned by the continuation chain and disposed on completion, abort, deadline, and unexpected failure.")]
    private static void StartChunkedRender(
        GanttScene scene,
        PixelDimensions dimensions,
        RasterBackground background,
        IExportContinuation continuation,
        OperationBudget budget,
        PngEncodeBudgeted encode,
        Action<PngExportBytes> onEncoded,
        Action<ExportPngOutcome> onFailed,
        Action<int>? onRenderChunk,
        CommandBoundary boundary,
        IExportProgressView? progressView)
    {
        RasterRenderSession session;
        try
        {
            session = CreateSession(scene, dimensions, background);
        }
        catch (PinnedFontException ex)
        {
            onFailed(ExportPngOutcome.Refuse(ExportPngRefusal.RenderRefused, ex.Message));
            return;
        }
        // CA1031: session creation has no continuation above it yet; an unexpected failure
        // must become the one typed outcome (which releases the CR07a guard), not escape.
#pragma warning disable CA1031
        catch (Exception ex)
#pragma warning restore CA1031
        {
            boundary.ReportFailure("OnExportPngClick", ex);
            onFailed(ExportPngOutcome.Refuse(ExportPngRefusal.UnexpectedFailure, string.Empty));
            return;
        }

        int chunkIndex = 0;

        void Fail(ExportPngOutcome outcome)
        {
            session.Dispose();
            onFailed(outcome);
        }

        void RenderChunk()
        {
            // R9.2: the stage is re-entered around EVERY continuation, never once around the
            // loop. The catch sits inside the scope, so a chunk-2 failure records
            // stage=export.render rather than ribbon-callback or chunk 1's phase. The encode
            // scope refines the stage to export.encode for the call that produces the bytes;
            // a delivery failure after this scope unwinds records export.write or
            // export.clipboard through LastStage, which is exactly the backstop's purpose.
            using (boundary.EnterStage("export.render"))
            {
                try
                {
                    // Repaint before the chunk blocks the STA again; without this
                    // the erased client area is never repainted between chunks.
                    progressView?.Refresh();
                    int chunkNumber = ++chunkIndex;
                    onRenderChunk?.Invoke(chunkNumber);

                    RenderChunkResult chunk = session.RenderNext(PngChunkPrimitives, budget);
                    if (!chunk.Complete)
                    {
                        continuation.Post(RenderChunk);
                        return;
                    }

                    progressView?.SetStage("Encoding the PNG...");
                    PngExportBytes png;
                    using (boundary.EnterStage("export.encode"))
                    {
                        try
                        {
                            png = encode(chunk.Result!, budget);
                        }
                        finally
                        {
                            chunk.Result!.Dispose();
                        }
                    }

                    session.Dispose();
                    onEncoded(png);
                }
                catch (OperationAbortedException ex)
                {
                    Fail(AbortedOutcome(ex));
                }
                // CA1031: this posted continuation has no command boundary above it. An
                // unexpected exception must become one boundary record and one dialog rather
                // than escape into Excel's posted-callback machinery (R9.1, R9.2).
#pragma warning disable CA1031
                catch (Exception ex)
#pragma warning restore CA1031
                {
                    boundary.ReportFailure("OnExportPngClick", ex);
                    Fail(ExportPngOutcome.Refuse(ExportPngRefusal.UnexpectedFailure, string.Empty));
                }
            }
        }

        // CR07a: the first post sits outside RenderChunk's own try. A throw here must route
        // through Fail so the session is disposed and the guard released, exactly like a
        // failure inside a later chunk.
        try
        {
            continuation.Post(RenderChunk);
        }
        // CA1031: same containment as RenderChunk's catch; no boundary sits above this post.
#pragma warning disable CA1031
        catch (Exception ex)
#pragma warning restore CA1031
        {
            boundary.ReportFailure("OnExportPngClick", ex);
            Fail(ExportPngOutcome.Refuse(ExportPngRefusal.UnexpectedFailure, string.Empty));
        }
    }

    /// <summary>
    /// Creates the render session that the continuation chain owns. Returning it from this
    /// method keeps the single `new` out of the continuation body, where CA2000 cannot see
    /// the disposal that happens on every terminal arm.
    /// </summary>
    private static RasterRenderSession CreateSession(
        GanttScene scene,
        PixelDimensions dimensions,
        RasterBackground background) =>
        new(scene, dimensions, background, fallbackSource: SystemFontFallbackSource.Default);

    /// <summary>Maps a typed abort to the silent cancel or the deadline outcome.</summary>
    private static ExportPngOutcome AbortedOutcome(OperationAbortedException exception) =>
        exception.Decision == OperationCheckpointDecision.Cancelled
            ? ExportPngOutcome.CancelledOutcome(0)
            : ExportPngOutcome.TimedOutOutcome(0);

    /// <summary>Presents the one sentence the outcome carries, if any.</summary>
    private static void PresentOutcome(
        ExportPngOutcome outcome,
        Action<string> successPresenter,
        Action<string> failurePresenter)
    {
        if (outcome.Succeeded)
        {
            successPresenter(outcome.Message);
        }
        else if (!outcome.Cancelled && !string.IsNullOrWhiteSpace(outcome.Message))
        {
            failurePresenter(outcome.Message);
        }
    }

    /// <summary>Records why the progress affordance could not be shown; the export continues.</summary>
    private static void RecordProgressUnavailable(Action<string>? trace, Exception exception) =>
        trace?.Invoke(string.Create(
            CultureInfo.InvariantCulture,
            $"gantt.export progress unavailable exception={exception.GetType().Name}"));

    /// <summary>The canvas background: the workbook's chart background, token fallback (R8.8 D1).</summary>
    /// <param name="settings">The workbook's effective settings map.</param>
    /// <returns>The explicit background so the edge pixels carry the chart background.</returns>
    /// <remarks>
    /// Reads the same key and the same catalogue fallback the scene uses
    /// (<see cref="GanttChartChrome.SettingKeyFor"/> / <see cref="GanttChartChrome.DefaultHexFor"/>),
    /// so a themed background cannot differ between the sheet and the image.
    /// </remarks>
    internal static RasterBackground ChartBackground(IReadOnlyDictionary<string, string> settings)
    {
        ArgumentNullException.ThrowIfNull(settings);
        string key = GanttChartChrome.SettingKeyFor(GanttChartChromeRole.Background);
#pragma warning disable IDE0046 // The short-circuit is the point: the value is only read when the key is present.
        if (settings.TryGetValue(key, out string? stored)
            && ColourHex.TryParse(stored, out ColourHex? parsed)
            && parsed is not null)
        {
            return RasterBackground.FromColour(parsed);
        }
#pragma warning restore IDE0046

        return RasterBackground.FromColour(
            ColourHex.Parse(GanttChartChrome.DefaultHexFor(GanttChartChromeRole.Background)));
    }

    /// <summary>
    /// Records the distinct style/family pairs among the scene's text primitives, so a
    /// font-refusal is diagnosable from the log. Counts and style keys only; a family-less
    /// style is named <c>none</c>, which is exactly the state the raster
    /// renderer refuses.
    /// </summary>
    /// <param name="scene">The export scene about to be rendered.</param>
    /// <param name="trace">The technical-record sink, or null to discard the line.</param>
    private static void TraceTextFamilies(GanttScene scene, Action<string>? trace)
    {
        if (trace is null)
        {
            return;
        }

        SortedDictionary<string, int> groups = new(StringComparer.Ordinal);
        foreach (SceneText text in scene.Primitives.OfType<SceneText>())
        {
            string family = string.IsNullOrWhiteSpace(text.Style.FontFamily)
                ? "<none>"
                : text.Style.FontFamily;
            string key = text.Style.StyleKey + "=" + family;
            groups[key] = groups.TryGetValue(key, out int count) ? count + 1 : 1;
        }

        trace("gantt.export text-families "
            + string.Join(";", groups.Select(pair => $"{pair.Key}x{pair.Value}")));
    }

    /// <summary>Maps a pre-flight refusal to this command's typed refusal.</summary>
    /// <param name="refusal">The pre-flight refusal, or null when unprobeable.</param>
    /// <returns>The command's refusal member.</returns>
    private static ExportPngRefusal TranslatePreflightRefusal(
        EditableExportPreflightRefusal? refusal) => refusal switch
        {
            EditableExportPreflightRefusal.TableReadRefused => ExportPngRefusal.TableReadRefused,
            EditableExportPreflightRefusal.ConfigReadRefused => ExportPngRefusal.ConfigReadRefused,
            EditableExportPreflightRefusal.MeasurementRefused => ExportPngRefusal.MeasurementRefused,
            EditableExportPreflightRefusal.ExportRequestRefused => ExportPngRefusal.ExportRequestRefused,
            EditableExportPreflightRefusal.BoundsRefused => ExportPngRefusal.BoundsRefused,
            EditableExportPreflightRefusal.NullRequest => ExportPngRefusal.MissingPreflight,
            EditableExportPreflightRefusal.MissingTableReader => ExportPngRefusal.MissingPreflight,
            EditableExportPreflightRefusal.MissingConfigReader => ExportPngRefusal.MissingPreflight,
            EditableExportPreflightRefusal.MissingGridMeasurement => ExportPngRefusal.MissingPreflight,
            EditableExportPreflightRefusal.MissingExportRequestFactory => ExportPngRefusal.MissingPreflight,
            EditableExportPreflightRefusal.MissingBoundsResolver => ExportPngRefusal.MissingPreflight,
            _ => ExportPngRefusal.MissingPreflight,
        };

    /// <summary>Builds this command's one actionable line for a pre-flight refusal.</summary>
    /// <param name="preflight">The refused pre-flight outcome.</param>
    /// <returns>The user-facing sentence; the shared pre-flight owns no text of its own.</returns>
    private static string DescribePreflightRefusal(EditableExportPreflightOutcome preflight) =>
        preflight.Refusal switch
        {
            EditableExportPreflightRefusal.TableReadRefused =>
                "The table could not be read, so no PNG was produced.",
            EditableExportPreflightRefusal.ConfigReadRefused =>
                ConfigRefusalMessage(preflight.ConfigRefusal),
            EditableExportPreflightRefusal.MeasurementRefused =>
                "The table could not be measured, so no PNG was produced.",
            EditableExportPreflightRefusal.ExportRequestRefused =>
                preflight.ExportRequestMessage
                ?? "The chart could not be prepared for export, so no PNG was produced.",
            EditableExportPreflightRefusal.BoundsRefused =>
                "The chart could not be measured for export, so no PNG was produced.",
            EditableExportPreflightRefusal.NullRequest => ConstructionMessage,
            EditableExportPreflightRefusal.MissingTableReader => ConstructionMessage,
            EditableExportPreflightRefusal.MissingConfigReader => ConstructionMessage,
            EditableExportPreflightRefusal.MissingGridMeasurement => ConstructionMessage,
            EditableExportPreflightRefusal.MissingExportRequestFactory => ConstructionMessage,
            EditableExportPreflightRefusal.MissingBoundsResolver => ConstructionMessage,
            _ => ConstructionMessage,
        };

    /// <summary>
    /// Builds the configuration refusal's one actionable line.
    /// </summary>
    /// <param name="refusal">The configuration reader's typed refusal, when one exists.</param>
    /// <returns>The user-facing sentence naming the remedy.</returns>
    /// <remarks>
    /// The reader's typed reason decides the remedy. A workbook whose configuration cannot be
    /// read in place needs a repair — a schema change has no migration (ADR-0029 D6), so Fix
    /// is the only command that can clear it — while an absent workbook needs one opened, and
    /// sending that user to Fix names a command that cannot help. The live 2026-11-24 report
    /// showed the old single sentence left the export a dead end until Refresh named Fix.
    /// </remarks>
    private static string ConfigRefusalMessage(ConfigReadRefusalReason? refusal) =>
        refusal == ConfigReadRefusalReason.NoActiveWorkbook
            ? "There is no active workbook to export, so no PNG was produced."
            : "The workbook's Gantt Creator configuration needs repair, so no PNG was produced. Run Fix, then export again.";

    /// <summary>Removes .NET's parameter-name suffix from an out-of-range message.</summary>
    /// <param name="message">The exception message.</param>
    /// <returns>The message a user can act on.</returns>
    private static string TrimParameterSuffix(string message)
    {
        int suffix = message.IndexOf(" (Parameter '", StringComparison.Ordinal);
        return suffix >= 0 ? message[..suffix] : message;
    }

    /// <summary>Renders through the production R8.4 entry.</summary>
    /// <param name="scene">The scene to draw.</param>
    /// <param name="dimensions">The validated pixel dimensions.</param>
    /// <param name="background">The explicit canvas background.</param>
    /// <returns>The owned pixel result.</returns>
    private static RasterRenderResult RenderLive(
        GanttScene scene,
        PixelDimensions dimensions,
        RasterBackground background) =>
        SceneRasterRenderer.Render(
            scene, dimensions, background,
            fallbackSource: SystemFontFallbackSource.Default);

    /// <summary>Encodes through the production R8.5 entry.</summary>
    /// <param name="result">The rendered pixel result.</param>
    /// <returns>The encoded PNG bytes.</returns>
    private static PngExportBytes EncodeLive(RasterRenderResult result) => PngExportEncoder.Encode(result);

    /// <summary>Writes and validates through the production R8.6 entry.</summary>
    /// <param name="png">The encoded bytes.</param>
    /// <param name="targetPath">The chosen path.</param>
    /// <returns>The write outcome.</returns>
    private static PngWriteOutcome WriteLive(PngExportBytes png, string targetPath) =>
        AtomicPngFileWriter.Write(png, targetPath);
}
