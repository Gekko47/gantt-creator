using System.Globalization;
using GanttCreator.Core.Logging;

namespace GanttCreator.AddIn;

/// <summary>
/// The single command error boundary for Ribbon callbacks and future
/// application commands. A command that completes normally produces no log
/// record and no dialog. A command that throws produces exactly one
/// rolling-log record (operation ID, command name, stage, Excel version,
/// exception type, HRESULT, redacted detail) and exactly one user-safe
/// dialog containing the operation ID. The boundary never throws.
/// </summary>
/// <remarks>
/// <para>
/// docs/02-ARCHITECTURE.md "Error handling": unexpected exceptions cross one
/// command boundary where they are logged and translated to a concise message
/// containing an operation ID; message boxes are never scattered through lower
/// layers. The boundary is a singleton per Excel session
/// (<see cref="Instance"/>, <see cref="SetLog"/>, <see cref="Reset"/>),
/// mirroring the <see cref="DiagnosticsService"/> pattern; the log reference is
/// injected by <see cref="AddInHost"/> and the boundary does not own its
/// lifetime.
/// </para>
/// <para>
/// CA1031: every failure path in <see cref="Run(string, Action)"/> is individually guarded — a
/// log-write failure or a dialog-show failure degrades to "fewer
/// notifications" instead of propagating into Excel. A ribbon callback that
/// propagates an exception surfaces as a host error dialog, which is why the
/// boundary itself must be failure-proof.
/// </para>
/// </remarks>
public sealed class CommandBoundary
{
    /// <summary>The stage recorded when no finer command stage was entered.</summary>
    private const string _callbackStage = "ribbon-callback";

    private static CommandBoundary? _instance;
    private static readonly Lock _instanceGate = new();

    /// <summary>
    /// The singleton instance for the current Excel session. Creates the
    /// boundary with the system clock and the production dialog on first
    /// access; the injected log may be absent until <see cref="SetLog"/> is
    /// called.
    /// </summary>
    public static CommandBoundary Instance
    {
        get
        {
            lock (_instanceGate)
            {
                _instance ??= new CommandBoundary();
                return _instance;
            }
        }
    }

    private readonly TimeProvider _timeProvider;
    private readonly Action<string> _presenter;
    private readonly Func<string> _excelVersionSource;
    private readonly Stack<string> _stages = new();
    private int _sequence;
    private IRollingLog? _log;
    private string? LastEnteredStage { get; set; }

    /// <summary>
    /// Creates the production boundary: system clock, TaskDialog presenter,
    /// live Excel-version probe. Internal so contract tests can construct a
    /// deterministic boundary (fixed clock, capturing presenter, injected
    /// log) without the singleton.
    /// </summary>
    /// <param name="timeProvider">Clock boundary for operation IDs; defaults to <see cref="TimeProvider.System"/>.</param>
    /// <param name="presenter">Receives the translated user message; defaults to the TaskDialog error dialog.</param>
    internal CommandBoundary(TimeProvider? timeProvider = null, Action<string>? presenter = null)
    {
        _timeProvider = timeProvider ?? TimeProvider.System;
        _presenter = presenter ?? CommandErrorDialog.Show;
        _excelVersionSource = ProbeExcelVersion;
    }

    /// <summary>
    /// Injects the rolling log reference. Called once per Excel session by
    /// <see cref="AddInHost"/> after the log is created. A boundary without a
    /// log still shows the user dialog; the record degrades to nothing.
    /// </summary>
    /// <param name="log">The rolling log.</param>
    public void SetLog(IRollingLog log) => _log = log ?? throw new ArgumentNullException(nameof(log));

    /// <summary>
    /// Returns the log injected via <see cref="SetLog"/>, for test
    /// verification only: the R1.6 teardown contract asserts that the
    /// boundary holds no log after <see cref="AddInHost.AutoClose"/>.
    /// Mirrors <c>RibbonStateService.GetRibbon()</c>.
    /// </summary>
    /// <returns>The injected log, or null after a reset.</returns>
    internal IRollingLog? GetLog() => _log;

    /// <summary>
    /// Resets the singleton and clears the log reference, so the next Excel
    /// session starts fresh. Called by <see cref="AddInHost.AutoClose"/>.
    /// </summary>
    internal static void Reset()
    {
        lock (_instanceGate)
        {
            _instance?._log = null;
            _instance = null;
        }
    }

    /// <summary>
    /// Enters a code-owned command stage for the duration of the returned scope
    /// (R9.2). Dispose the scope with <c>using</c>; stages unwind in reverse order.
    /// </summary>
    /// <param name="stage">The lowercase dot-separated stage token from the closed table.</param>
    /// <returns>The scope that pops the stage.</returns>
    /// <exception cref="ArgumentException"><paramref name="stage"/> is null, empty, or whitespace.</exception>
    public IDisposable EnterStage(string stage)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(stage);
        _stages.Push(stage);
        LastEnteredStage = stage;
        return new StageScope(this, stage);
    }

    /// <summary>
    /// Gets the innermost active stage, or <c>ribbon-callback</c> when no command
    /// stage is active.
    /// </summary>
    internal string CurrentStage => _stages.Count > 0 ? _stages.Peek() : _callbackStage;

    /// <summary>
    /// Gets the most recently entered stage. It survives the <c>using</c> unwind,
    /// so the boundary can name the phase that failed after every scope has popped.
    /// </summary>
    internal string LastStage =>
        string.IsNullOrWhiteSpace(LastEnteredStage) ? _callbackStage : LastEnteredStage;

    private void ResetStageState()
    {
        _stages.Clear();
        LastEnteredStage = null;
    }

    private void PopStage(string stage)
    {
        if (_stages.Count == 0 || !string.Equals(_stages.Peek(), stage, StringComparison.Ordinal))
        {
            throw new InvalidOperationException(
                "Command stage scopes must be disposed in reverse order.");
        }

        _ = _stages.Pop();
    }

    /// <summary>The one-shot scope returned by <see cref="EnterStage"/>.</summary>
    private sealed class StageScope(CommandBoundary owner, string stage) : IDisposable
    {
        private bool _disposed;

        /// <inheritdoc />
        public void Dispose()
        {
            ObjectDisposedException.ThrowIf(_disposed, this);
            _disposed = true;
            owner.PopStage(stage);
        }
    }

    /// <summary>
    /// Runs one command across the boundary. On success the command runs and
    /// nothing is logged or shown. On a thrown exception exactly one log
    /// record and one user-safe dialog are produced, and the exception never
    /// escapes this method.
    /// </summary>
    /// <param name="commandName">The stable command identifier (the Ribbon control ID, e.g. <c>btnDiagnostics</c>).</param>
    /// <param name="command">The command delegate.</param>
    /// <exception cref="ArgumentNullException"><paramref name="commandName"/> or <paramref name="command"/> is <see langword="null"/>.</exception>
    /// <exception cref="ArgumentException"><paramref name="commandName"/> is empty or whitespace.</exception>
    public void Run(string commandName, Action command)
    {
        ArgumentNullException.ThrowIfNull(commandName);
        if (string.IsNullOrWhiteSpace(commandName))
        {
            throw new ArgumentException("Command name must not be empty.", nameof(commandName));
        }

        ArgumentNullException.ThrowIfNull(command);
        Run(() => commandName, command, commandName);
    }

    /// <summary>
    /// Runs one command across the boundary with deferred command-name
    /// resolution. The resolver runs inside the boundary: a resolver failure
    /// degrades to <paramref name="fallbackCommandName"/> so the failure
    /// still produces one log record and one dialog.
    /// </summary>
    /// <param name="resolveCommandName">Resolves the stable command identifier (may probe COM state).</param>
    /// <param name="command">The command delegate.</param>
    /// <param name="fallbackCommandName">Used when the resolver throws or returns blank.</param>
    /// <exception cref="ArgumentNullException"><paramref name="resolveCommandName"/>, <paramref name="command"/>, or <paramref name="fallbackCommandName"/> is <see langword="null"/>.</exception>
    /// <exception cref="ArgumentException"><paramref name="fallbackCommandName"/> is empty or whitespace.</exception>
    public void Run(Func<string> resolveCommandName, Action command, string fallbackCommandName)
    {
        ArgumentNullException.ThrowIfNull(resolveCommandName);
        ArgumentNullException.ThrowIfNull(command);
        ArgumentNullException.ThrowIfNull(fallbackCommandName);
        if (string.IsNullOrWhiteSpace(fallbackCommandName))
        {
            throw new ArgumentException("Command name must not be empty.", nameof(fallbackCommandName));
        }

        // CA1031: the command boundary is the one place where a generic catch
        // is the product contract — an unexpected exception crossing the
        // boundary must be logged and translated, never propagated into Excel
        // (docs/02-ARCHITECTURE.md "Error handling"). Specific categories are
        // handled inside the translator. The resolver runs inside the same
        // try so a COM control-ID probe failure is reported, not thrown.
#pragma warning disable CA1031
        string commandName = fallbackCommandName;
        ResetStageState();
        using IDisposable callbackStage = EnterStage(_callbackStage);
        try
        {
            commandName = SafeResolveCommandName(resolveCommandName, fallbackCommandName);
            // Debug-only force-failure hook (compiled out of Release). Lets the
            // required Office gate demonstrate a forced callback failure without
            // a throwaway spike. See docs/work-items/R1.4-command-error-boundary.md.
            DebugForceFailure.ThrowIfRequested(commandName);
            command();
            LastEnteredStage = null;
        }
        catch (Exception ex)
        {
            ReportFailure(commandName, ex);
        }
#pragma warning restore CA1031
    }

    /// <summary>
    /// Resolves the command name without swallowing resolver exceptions: a
    /// blank result degrades to <paramref name="fallbackCommandName"/>, but a
    /// resolver failure propagates to the outer <see cref="Run(Func{string},Action,string)"/>
    /// catch so the failure is reported (not silently degraded). The outer catch
    /// still produces one log record and one dialog under the resolved name.
    /// </summary>
    /// <param name="resolveCommandName">Resolves the stable command identifier.</param>
    /// <param name="fallbackCommandName">Used when the resolver returns blank.</param>
    private static string SafeResolveCommandName(Func<string> resolveCommandName, string fallbackCommandName)
    {
        string resolved = resolveCommandName();
        return string.IsNullOrWhiteSpace(resolved) ? fallbackCommandName : resolved;
    }

    /// <summary>
    /// The single failure path: exactly one log record, then exactly one
    /// user-safe dialog. Each step is individually guarded so a double
    /// failure still never propagates into Excel.
    /// </summary>
    /// <param name="commandName">The command identifier that failed.</param>
    /// <param name="ex">The caught exception.</param>
    /// <remarks>
    /// Internal so a posted continuation with no boundary above it (the R9.1 chunked
    /// export) can route its one unexpected exception through the same record/dialog path
    /// instead of escaping into Excel's posted-callback machinery.
    /// </remarks>
    internal void ReportFailure(string commandName, Exception ex)
    {
        string operationId = NextOperationId();
        WriteErrorRecord(commandName, ex, operationId);
        ShowTranslatedDialog(ex, operationId);
    }

    /// <summary>
    /// Writes the one technical error record to the rolling log, if a log is
    /// injected. Never throws: a log-write failure degrades to no record,
    /// which is the safe direction inside an exception handler (the dialog
    /// still shows).
    /// </summary>
    /// <param name="commandName">The command identifier that failed.</param>
    /// <param name="ex">The caught exception.</param>
    /// <param name="operationId">The operation ID for this failure.</param>
    private void WriteErrorRecord(string commandName, Exception ex, string operationId)
    {
        // CA1031: this runs inside an exception handler; recording must never
        // introduce a new failure path.
#pragma warning disable CA1031
        try
        {
            string hresult = ex.HResult.ToString("X8", CultureInfo.InvariantCulture);
            _log?.Write(
                "CommandError: op={0} command={1} stage={2} excel-version={3} excel-build={4} exception={5} hresult=0x{6}",
                operationId,
                commandName,
                LastStage,
                _excelVersionSource(),
                OfficeBuildInfo.Build?.ToString(CultureInfo.InvariantCulture) ?? "unknown",
                ex.GetType().FullName,
                hresult);
        }
        catch
        {
            // Intentionally empty: the record degrades to nothing; the dialog
            // still shows.
        }
#pragma warning restore CA1031
    }

    /// <summary>
    /// Translates the exception to a user-safe message and shows exactly one
    /// dialog. Never throws: a dialog failure degrades to no dialog.
    /// </summary>
    /// <param name="ex">The caught exception.</param>
    /// <param name="operationId">The operation ID for this failure.</param>
    private void ShowTranslatedDialog(Exception ex, string operationId)
    {
        string message = CommandErrorTranslator.Translate(ex, operationId);
        // CA1031: the presenter (TaskDialog or test capture) must never make
        // the boundary throw.
#pragma warning disable CA1031
        try
        {
            _presenter(message);
        }
        catch
        {
            // Intentionally empty: a dialog failure degrades to no dialog.
        }
#pragma warning restore CA1031
    }

    /// <summary>
    /// Writes a technical record to the rolling log, degrading to nothing
    /// when no log is injected or the write fails. Adapters that report a
    /// best-effort degradation outside the command-error path -- for example
    /// the application-state scope's refused setting writes -- call this; the
    /// caller owns the operation ID and the message wording.
    /// </summary>
    /// <param name="message">The technical record to write.</param>
    internal void WriteTechnicalRecord(string message)
    {
        // CA1031: a logging failure must never escape into Excel.
#pragma warning disable CA1031
        try
        {
            _log?.Write("TechnicalRecord: {0}", message);
        }
        catch
        {
            // Intentionally empty: the record degrades to nothing.
        }
#pragma warning restore CA1031
    }

    /// <summary>
    /// Invokes a user-facing presenter, degrading to no presentation when the host
    /// refuses it. The single authority for the "a dialog failure must not escape into
    /// Excel" policy; commands call this instead of carrying their own copy.
    /// </summary>
    /// <param name="presenter">The user-safe message presenter.</param>
    /// <param name="message">The message to present.</param>
    /// <exception cref="ArgumentNullException"><paramref name="presenter"/> is <see langword="null"/>.</exception>
    internal static void SafePresent(Action<string> presenter, string message)
    {
        ArgumentNullException.ThrowIfNull(presenter);

        // CA1031: a presenter failure is outside command behaviour; the work has
        // already happened and must not be turned into an escaping exception.
#pragma warning disable CA1031
        try
        {
            presenter(message);
        }
        catch
        {
            // Intentionally empty: the dialog degrades to nothing.
        }
#pragma warning restore CA1031
    }

    /// <summary>
    /// Produces the next deterministic operation ID:
    /// <c>GC-&lt;yyyyMMdd-HHmmss-fff&gt;-&lt;NN&gt;</c> in UTC with invariant
    /// culture; <c>NN</c> is a per-instance monotonic counter that makes
    /// multiple failures in the same millisecond distinguishable.
    /// </summary>
    /// <returns>The operation ID.</returns>
    private string NextOperationId()
    {
        DateTimeOffset now = _timeProvider.GetUtcNow();
        string sequence = Interlocked.Increment(ref _sequence).ToString("00", CultureInfo.InvariantCulture);
        return string.Create(
            CultureInfo.InvariantCulture,
            $"GC-{now:yyyyMMdd}-{now:HHmmss}-{now:fff}-{sequence}");
    }

    /// <summary>
    /// Probes the Excel version for the technical record. Called inside an
    /// exception handler, so any probe failure degrades to "unknown" and the
    /// record still reports the remaining fields.
    /// </summary>
    /// <returns>The Excel version in invariant culture, or "unknown".</returns>
    private static string ProbeExcelVersion()
    {
        // CA1031: ExcelDnaUtil reads host state that may be in an early-load
        // or teardown state during a failure path; a probe failure must not
        // propagate out of the record writer.
#pragma warning disable CA1031
        try
        {
            return ExcelDna.Integration.ExcelDnaUtil.ExcelVersion.ToString("0.0", CultureInfo.InvariantCulture);
        }
        catch
        {
            return "unknown";
        }
#pragma warning restore CA1031
    }
}
