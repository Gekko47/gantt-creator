using System.Diagnostics.CodeAnalysis;
using System.Globalization;
using ExcelDna.Integration;
using GanttCreator.Core;
using GanttCreator.Core.Logging;
using GanttCreator.Office;

namespace GanttCreator.AddIn;

/// <summary>
/// The Excel-DNA entry point. <c>AutoOpen</c> writes one open record and
/// <c>AutoClose</c> one close record to the local rolling log; neither ever
/// propagates an exception into Excel, because an unhandled entry-point
/// exception aborts the add-in load with a host error dialog. Every
/// failure degrades to "no log record", which is the safe direction for a
/// logging-only operation.
/// </summary>
/// <param name="identitySource">Supplies the load-session identity.</param>
/// <param name="logSource">Supplies the rolling log.</param>
/// <param name="applicationAdapterSource">
/// Supplies the Excel application adapter during <see cref="AutoOpen"/>.
/// Defaults to the production <c>ExcelDnaUtil.Application</c> probe;
/// injectable so the <see cref="AutoClose"/> teardown order is
/// contract-testable outside Excel (work item R1.6).
/// </param>
/// <param name="officeApplicationSource">
/// Supplies the raw Excel application object for the R9.2 build probe. Defaults
/// to <c>ExcelDnaUtil.Application</c>; injectable so the probe and its reset are
/// contract-testable outside Excel.
/// </param>
/// <exception cref="ArgumentNullException">A source is <see langword="null"/>.</exception>
[SuppressMessage("Design", "CA1001:Types that own disposable fields should be disposable",
    Justification = "AddInHost is an Excel-DNA IExcelAddIn entry point, not a disposable type. " +
    "Deterministic teardown runs through AutoClose, which disposes the owned rolling log " +
    "instead of implementing IDisposable.")]
public sealed class AddInHost(
    Func<AddInIdentity> identitySource,
    Func<IRollingLog> logSource,
    Func<IExcelApplicationAdapter?>? applicationAdapterSource = null,
    Func<object?>? officeApplicationSource = null) : IExcelAddIn
{
    private readonly Func<AddInIdentity> _identitySource =
        identitySource ?? throw new ArgumentNullException(nameof(identitySource));

    private readonly Func<IRollingLog> _logSource =
        logSource ?? throw new ArgumentNullException(nameof(logSource));

    // Defaults to the production ExcelDnaUtil.Application probe; injectable
    // so the AutoClose teardown order is contract-testable outside Excel
    // (work item R1.6). A source may return null, meaning "the host has not
    // exposed an application yet"; RibbonStateService.Activate re-probes for it
    // later rather than being handed an adapter that can never see one.
    private readonly Func<IExcelApplicationAdapter?> _applicationAdapterSource =
        applicationAdapterSource ?? DefaultApplicationAdapterSource;

    private readonly Func<object?> _officeApplicationSource =
        officeApplicationSource ?? DefaultOfficeApplicationSource;

    private IRollingLog? _log;
    private string? _sessionToken;

    /// <summary>
    /// Creates the add-in host with the production identity and log
    /// sources. Excel-DNA requires this public parameterless constructor.
    /// </summary>
    public AddInHost()
        : this(DefaultIdentitySource, AddInLogFactory.Create)
    {
    }

    /// <summary>
    /// Generates one per-load session token (work item R1.6 D5). The token
    /// correlates the <c>open</c>/<c>close</c> pair of a single
    /// <c>AutoOpen</c>/<c>AutoClose</c> cycle in the shared log. It is
    /// deliberately not a GUID or long hex string: Core's
    /// <see cref="Redactor"/> masks both to <c>[guid]</c>/<c>[token]</c> on
    /// disk, which would destroy correlation. The alphabet below excludes
    /// <c>a</c>–<c>f</c> so a 12-character token can never match the long-hex
    /// pattern; the timestamp prefix keeps separately generated tokens
    /// distinct.
    /// </summary>
    /// <returns>A redaction-safe correlation token.</returns>
    internal static string GenerateSessionToken()
    {
        Span<char> token = stackalloc char[12];
        // Draw one nibble at a time and map 10-15 to g-p (never a-f), so the
        // 12-character suffix can never match the Redactor's long-hex
        // pattern; the timestamp prefix keeps separately generated tokens
        // distinct even within one second boundary.
        int filled = 0;
        while (filled < token.Length)
        {
            int value = System.Security.Cryptography.RandomNumberGenerator.GetInt32(0, 16);
            token[filled++] = value < 10 ? (char)('0' + value) : (char)('g' + (value - 10));
        }
        return string.Create(
            CultureInfo.InvariantCulture,
            $"s{DateTimeOffset.UtcNow.ToUnixTimeSeconds():x}-{new string(token)}");
    }

    /// <summary>
    /// Excel-DNA entry point invoked when the XLL loads. Writes exactly one
    /// open record; failures degrade to no logging instead of propagating
    /// into Excel.
    /// </summary>
    public void AutoOpen()
    {
        // CA1031: The Excel-DNA entry point must never propagate an exception
        // into Excel — an unhandled AutoOpen exception aborts the add-in load
        // with a host error dialog. Every failure below (log creation,
        // identity probe, write) degrades to "no log record", which is the
        // safe direction for a logging-only operation. Core's RollingLog
        // already contains its own write/rotation failures; this guard
        // covers the AddIn-owned sources around it.
        try
        {
            IRollingLog log = _logSource();
            try
            {
                AddInIdentity identity = _identitySource();
                LogOpenRecord(log, identity);
                _sessionToken = identity.SessionToken;
            }
            catch
            {
                log.Dispose();
                throw;
            }
            _log = log;

            // Wire the log into the diagnostics service and the command
            // boundary so the ribbon's Diagnostics button can display the
            // active log path and the boundary can write its error records.
            // SetLog only stores the reference (its only throw is a
            // null-argument guard, unreachable for the non-null local above);
            // any other unforeseen failure is handled by the catch below,
            // so AutoOpen stays never-throwing.
            DiagnosticsService.Instance.SetLog(log);
            CommandBoundary.Instance.SetLog(log);

            // R9.2: capture the Office build once for the structured error record.
            // Probe never throws; the source itself is the only host read here.
            OfficeBuildInfo.Probe(_officeApplicationSource());
        }
#pragma warning disable CA1031
        catch
#pragma warning restore CA1031
        {
            // Intentionally empty: no log record, no propagation. See the
            // justification comment above. The candidate log is disposed on
            // the failure path so AutoClose cannot emit an unmatched close
            // record; _log is only assigned after LogOpen succeeds.
        }

        // Arm the Ribbon state service in a separate guarded step so that
        // this runs even when log creation, LogOpen, or SetLog failed above.
        // The default source yields no adapter when Excel-DNA has not exposed
        // an application yet; the service then reports "not determinable"
        // (which keeps the previous value) and retries on the next Activate.
        // Note that ExcelDnaUtil.Application is NOT null merely because the
        // process is not an Excel add-in host: it resolves the running Excel
        // instance, so it is also non-null in a test process started while
        // Excel happens to be open. Nothing here may depend on that difference.
        // The state service never writes a log record, so the one-record
        // contract above holds. Any failure from ExcelDnaUtil.Application or
        // RibbonStateService is swallowed here so it never escapes AutoOpen.
        try
        {
            RibbonStateService.Instance.SetApplicationAdapter(
                _applicationAdapterSource());
            RibbonStateService.Instance.SetLogAvailabilitySource(
                () => !string.IsNullOrWhiteSpace(DiagnosticsService.Instance.LogFilePath));
            // The catalogue writer's host-rejection evidence rides the same
            // rolling log (null-safe: a failed log creation degrades to no
            // record, never to a failed write).
            RibbonStateService.Instance.SetCatalogueWriter(
                new ExcelConfigCatalogueWriter(ExcelDnaUtil.Application, log: _log));
            // R8.9 repair-loop evidence: the reader records which catalogue table
            // refused and with what row counts, because the user-facing sentence
            // names only the reason and a settings-only repair could not otherwise
            // be told apart from a repair aimed at the wrong table.
            RibbonStateService.Instance.SetCatalogueReader(
                new ExcelConfigCatalogueReader(
                    ExcelDnaUtil.Application,
                    CommandBoundary.Instance.WriteTechnicalRecord));
            // R5.26 D5: the open-time reconcile is injected, never a static live-Excel call, so a
            // test can substitute an inert fake. It shares the session arming and ownership
            // memories the refresh path uses, so the first command after open sees the adoption.
            RibbonStateService.Instance.SetProtectionReconciler(
                new WorksheetProtectionReconciler(
                    new ExcelWorksheetProtectionPort(
                        ExcelDnaUtil.Application,
                        CommandBoundary.Instance.WriteTechnicalRecord),
                    ProtectionArmingState.Shared,
                    ProtectionOwnershipSource.Shared,
                    CommandBoundary.Instance.WriteTechnicalRecord));

            // R5.18h: the column dropdown applies its choice to the live table through
            // this port, so the ribbon and the repair paths write the same columns.
            RibbonStateService.Instance.SetColumnVisibilityPort(
                new ExcelColumnVisibilityPort(ExcelDnaUtil.Application));
            RibbonStateService.Instance.SetTableReader(
                new ExcelGanttTableReader(ExcelDnaUtil.Application));
            // R5.5 ruling 6: the standalone selection identifier feeds the
            // label dropdown's per-row gating and item list. It is separate
            // from the workbook-state adapter, which keeps its single
            // responsibility, and R5.10 reuses it for fill/stroke.
            RibbonStateService.Instance.SetSelectionIdentifier(
                new ExcelSelectionIdentifier(ExcelDnaUtil.Application));
            RibbonStateService.Instance.SetPanelGridMeasurementPort(
                new ExcelPanelGridMeasurement(ExcelDnaUtil.Application));
            RibbonStateService.Instance.Activate();
        }
#pragma warning disable CA1031
        catch (Exception exception)
#pragma warning restore CA1031
        {
            // Armed nothing: every gated command will stay disabled. Record it
            // once, so a dead ribbon has evidence instead of silence.
            CommandBoundary.Instance.WriteTechnicalRecord(
                $"gantt.addin arm failed type={exception.GetType().FullName}");
        }

        // ExcelDnaUtil.Application may be null during AutoOpen (before Excel-DNA
        // has fully initialized) but becomes available once the XLL is loaded.
        // Queue Activate() on the main STA thread so the auto-refresh scheduler
        // can subscribe to sheet changes even when the ribbon onLoad callback
        // does not fire (for example, when Excel is started invisible). The
        // ribbon onLoad also calls Activate(), so this is a belt-and-suspenders
        // fallback.
#pragma warning disable CA1031
        try
        {
            ExcelAsyncUtil.QueueAsMacro(() =>
            {
                try
                {
                    if (ExcelDnaUtil.Application is not null)
                    {
                        RibbonStateService.Instance.Activate();
                    }
                }
                catch
                {
                    // A failure inside the queued callback must not escape.
                }
            });
        }
        catch
        {
            // QueueAsMacro ITSELF throws outside a live Excel host (the unit-test
            // harness has no host), and AutoOpen must never surface that. In a real
            // session the ribbon onLoad calls Activate() regardless, so nothing is
            // lost by degrading here.
        }
#pragma warning restore CA1031

    }

    /// <summary>
    /// Excel-DNA entry point invoked when the XLL unloads. Tears down in one
    /// deterministic order (work item R1.6): the owned COM event connection
    /// is detached first, then the session-scoped protection and delta state
    /// is forgotten, then one close record is written, then every session
    /// singleton drops its log reference, and the log is disposed last.
    /// Failures degrade instead of propagating into Excel.
    /// </summary>
    public void AutoClose()
    {
        // CA1031: Teardown must never propagate into Excel — an exception
        // from AutoClose surfaces as a host error during unload. Each step is
        // guarded separately (same shape as ExcelApplicationAdapter.Dispose)
        // so one failure cannot block the remaining steps; a failure degrades
        // to "that step not done".
#pragma warning disable CA1031
        // Step 1 (work item R1.6): detach the one owned COM resource — the
        // workbook-state event connection — before anything else, so a
        // workbook-state event can no longer fire into services mid-teardown.
        // Reset never throws by contract (every detach failure is guarded
        // inside the subscription itself); this guard is defence in depth so
        // a failure here cannot skip steps 2-5.

        try
        {
            RibbonStateService.Reset();
        }
        catch
        {
            // Intentionally empty: teardown degrades silently. See the
            // justification comment above.
        }

        // Step 2: forget the session-scoped protection window, delta cache and
        // arming memory, so a reloaded add-in cannot reuse a window built over
        // this load's Excel application object. Guarded separately because a
        // failure means only that the next load rebuilds them, which is safe.
        try
        {
            RefreshSheetCommand.ResetSessionState();
        }
        catch
        {
            // Intentionally empty: teardown degrades silently. See the
            // justification comment above.
        }

        // Step 3: exactly one close record carrying this load's session
        // token. A write failure degrades to a missing close record and must
        // not skip the log-reference drops below.
        try
        {
            if (_log is not null)
            {
                new AddInLifecycle(_log).LogClose(_sessionToken);
            }
        }
        catch
        {
            // Intentionally empty: teardown degrades silently. See the
            // justification comment above.
        }

        // Step 4: drop the command boundary's log reference BEFORE the log is
        // disposed, so it cannot hold (or write through) a disposed log. The
        // reset only clears references under a lock.
        try
        {
            CommandBoundary.Reset();
            OfficeBuildInfo.Reset();
        }
        catch
        {
            // Intentionally empty: teardown degrades silently. See the
            // justification comment above.
        }

        // Step 5: drop the diagnostics service's log reference, guarded
        // separately from step 4 so a boundary-reset failure cannot leave the
        // diagnostics singleton holding the log that step 6 is about to
        // dispose.
        try
        {
            DiagnosticsService.Reset();
        }
        catch
        {
            // Intentionally empty: teardown degrades silently. See the
            // justification comment above.
        }

        // Step 6: the log is disposed last, when no other component holds it.
        // Disposal exceptions are suppressed so AutoClose never propagates
        // into Excel.
        try
        {
            _log?.Dispose();
        }
        catch
        {
            // Intentionally empty: see the disposal rationale above.
        }
        finally
        {
            _log = null;
            _sessionToken = null;
        }
#pragma warning restore CA1031
    }
    /// <summary>
    /// Writes the <c>open</c> record with a bounded retry so a transient
    /// write hiccup (for example the rolling log re-opening its file while it
    /// rotates) can never silently drop the one record the load attribution
    /// test depends on. A persistent failure is observable through the test's
    /// log assertion — <see cref="DiagnosticsService"/> cannot record it here,
    /// because its log reference is only injected after <c>LogOpen</c>
    /// succeeds.
    /// </summary>
    internal static void LogOpenRecord(IRollingLog log, AddInIdentity identity)
    {
        for (int attempt = 0; attempt < 2; attempt++)
        {
            try
            {
                new AddInLifecycle(log).LogOpen(identity);
                return;
            }
            catch
            {
                if (attempt == 1)
                {
                    throw;
                }
            }
        }
    }

    /// <summary>
    /// The production application-adapter source: an adapter over the Excel
    /// application object supplied by the Excel-DNA host.
    /// </summary>
    /// <remarks>
    /// Returns null rather than an adapter built over a null application when
    /// Excel-DNA has not exposed the application yet. That null is what lets
    /// <see cref="RibbonStateService.Activate"/> tell "nothing injected yet" from
    /// "injected", and adopt the application once the ribbon <c>onLoad</c> or the
    /// queued fallback runs.
    /// </remarks>
    /// <returns>The live application adapter, or null when the host supplied none.</returns>
    private static IExcelApplicationAdapter? DefaultApplicationAdapterSource()
    {
        object? application = ExcelDnaUtil.Application;
        return application is null ? null : new ExcelApplicationAdapter(application);
    }

    /// <summary>
    /// The production Office-application source for the R9.2 build probe. A host
    /// read failure degrades to null so AutoOpen continues and the record writes
    /// <c>excel-build=unknown</c>.
    /// </summary>
    /// <returns>The live application object, or null.</returns>
    private static object? DefaultOfficeApplicationSource()
    {
        // CA1031: ExcelDnaUtil reads host state that may be in an early-load or
        // teardown state; the build is diagnostic-only and must never escape.
#pragma warning disable CA1031
        try
        {
            return ExcelDnaUtil.Application;
        }
        catch
        {
            return null;
        }
#pragma warning restore CA1031
    }

    private static AddInIdentity DefaultIdentitySource()
    {
        // CA1031: Each identifier is probed while Excel may be in an
        // early-load or teardown state (ExcelDnaUtil reads host state).
        // A probe failure yields "unknown" for that field so the open
        // record still reports the remaining identifiers; it must never
        // propagate into AutoOpen.
        string excelVersion = "unknown";
        string xllFileName = "unknown";
#pragma warning disable CA1031
        try
        {
            excelVersion = ExcelDnaUtil.ExcelVersion.ToString("0.0", CultureInfo.InvariantCulture);
        }
        catch
        {
            // Intentionally empty: identifier degrades to "unknown".
        }

        try
        {
            xllFileName = Path.GetFileName(ExcelDnaUtil.XllPath);
        }
        catch
        {
            // Intentionally empty: identifier degrades to "unknown".
        }
#pragma warning restore CA1031

        return new AddInIdentity(
            VersionInfo.InformationalVersion,
            excelVersion,
            Environment.Is64BitProcess ? "x64" : "x86",
            string.IsNullOrWhiteSpace(xllFileName) ? "unknown" : xllFileName,
            GenerateSessionToken());
    }
}
