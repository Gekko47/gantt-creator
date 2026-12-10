// Namespace alias rather than a wholesale using: Microsoft.Office.Interop.Excel
// declares its own Action type, which would collide with System.Action under a
// plain `using Microsoft.Office.Interop.Excel;`.
using Excel = Microsoft.Office.Interop.Excel;

namespace GanttCreator.Office;

/// <summary>
/// Live <see cref="IExcelApplicationAdapter"/> over the Excel application object
/// supplied by the host at add-in load.
/// </summary>
/// <remarks>
/// <para>
/// COM ownership: the Excel <c>Application</c> object and the <c>Workbook</c>
/// objects reachable from <c>ActiveWorkbook</c> are Excel-owned shared roots.
/// This adapter takes no ownership of them, never calls
/// <c>FinalReleaseComObject</c>, and force-releases nothing. The one resource it
/// owns is its event connection, which is detached exactly once.
/// </para>
/// <para>
/// Every member degrades instead of throwing: the adapter is reached from
/// Ribbon state callbacks and from Excel application events, where a
/// propagating exception surfaces as a host error dialog.
/// </para>
/// </remarks>
public sealed class ExcelApplicationAdapter : IExcelApplicationAdapter
{
    private readonly Excel.Application? _application;
    private readonly Excel.AppEvents_Event? _events;

    /// <summary>
    /// Creates an application adapter over the Excel application object.
    /// </summary>
    /// <param name="application">
    /// The Excel application object (for example <c>ExcelDnaUtil.Application</c>), or
    /// <see langword="null"/> when the host supplied none (unit tests, non-Excel
    /// host). A foreign object fails the interface casts and degrades to "not
    /// determinable" with no event connection.
    /// </param>
    public ExcelApplicationAdapter(object? application)
    {
        _application = application as Excel.Application;

        // Events are bound through the AppEvents_Event interface: `NewWorkbook`
        // would otherwise be ambiguous with _Application.NewWorkbook (the method
        // that creates a workbook).
        // Cast through _application rather than from `application` directly:
        // `Excel.Application` inherits from `Excel.AppEvents_Event`, so if the
        // application object was successfully cast, the event interface will also
        // be available. Casting directly from object? to AppEvents_Event can fail
        // on the Excel-DNA RCW even when the Application cast succeeds.
        _events = _application;
    }

    /// <inheritdoc />
    public bool? HasActiveWorkbook()
    {
        Excel.Application? application = _application;
        if (application is null)
        {
            return null;
        }

        // CA1031: this read runs on the Ribbon state path and inside Excel
        // application-event handlers, where a propagating COM failure surfaces
        // as a host error. A failed probe reports "not determinable" so the
        // state service keeps its previous snapshot.
#pragma warning disable CA1031
        try
        {
            Excel.Workbook? workbook = application.ActiveWorkbook;
            return workbook is not null;
        }
        catch
        {
            return null;
        }
#pragma warning restore CA1031
    }

    /// <inheritdoc />
    public string? ActiveWorkbookFolder()
    {
        Excel.Application? application = _application;
        if (application is null)
        {
            return null;
        }

        // CA1031: this read runs on a click path and inside Excel event handlers, where a
        // propagating COM failure surfaces as a host error. A failed probe reports "not
        // determinable" so the dialog opens at its own default.
#pragma warning disable CA1031
        try
        {
            Excel.Workbook? workbook = application.ActiveWorkbook;
            if (workbook is null)
            {
                return null;
            }

            string path = workbook.Path;
            return string.IsNullOrWhiteSpace(path) ? null : path;
        }
        catch
        {
            return null;
        }
#pragma warning restore CA1031
    }

    /// <inheritdoc />
    public void ShowStatusBar(string message)
    {
        ArgumentNullException.ThrowIfNull(message);

        Excel.Application? application = _application;
        if (application is null)
        {
            return;
        }

        // CA1031: this write runs on the Ribbon state path, where a
        // propagating COM failure surfaces as a host error. A failed write
        // loses the message and nothing more.
#pragma warning disable CA1031
        try
        {
            application.StatusBar = message;
        }
        catch
        {
            // Intentionally empty: the message is lost; the state is not.
        }
#pragma warning restore CA1031
    }

    /// <inheritdoc />
    public void ClearStatusBar()
    {
        Excel.Application? application = _application;
        if (application is null)
        {
            return;
        }

#pragma warning disable CA1031
        try
        {
            // Setting StatusBar to false restores Excel's automatic status text.
            application.StatusBar = false;
        }
        catch
        {
            // Intentionally empty: clearing the status bar is best-effort.
        }
#pragma warning restore CA1031
    }

    /// <inheritdoc />
    public bool? IsStatusBarVisible()
    {
        Excel.Application? application = _application;
        if (application is null)
        {
            return null;
        }

        // CA1031: this read runs on the Ribbon state path, where a propagating COM failure
        // surfaces as a host error. A failed probe reports "not determinable", and the caller
        // keeps the non-modal status-bar channel.
#pragma warning disable CA1031
        try
        {
            return application.DisplayStatusBar;
        }
        catch
        {
            return null;
        }
#pragma warning restore CA1031
    }

    /// <inheritdoc />
    public IDisposable SubscribeWorkbookStateChanged(Action handler)
    {
        ArgumentNullException.ThrowIfNull(handler);

        Excel.AppEvents_Event? events = _events;
        if (events is null)
        {
            return InertSubscription.Instance;
        }

        WorkbookStateSubscription subscription = new WorkbookStateSubscription(events, handler);
        subscription.Attach();
        return subscription;
    }

    /// <inheritdoc />
    public IDisposable SubscribeSheetChanged(Action<string?> handler)
    {
        ArgumentNullException.ThrowIfNull(handler);

        Excel.AppEvents_Event? events = _events;
        return events is null
            ? InertSheetChangeSubscription.Instance
            : new SheetChangeSubscription(events, handler);
    }

    /// <inheritdoc />
    public IDisposable SubscribeSheetActivated(Action handler)
    {
        ArgumentNullException.ThrowIfNull(handler);

        Excel.AppEvents_Event? events = _events;
        return events is null
            ? InertSheetChangeSubscription.Instance
            : new SheetActivateSubscription(events, handler);
    }

    /// <inheritdoc />
    public IDisposable SubscribeWorkbookActivated(Action handler)
    {
        ArgumentNullException.ThrowIfNull(handler);

        Excel.AppEvents_Event? events = _events;
        return events is null
            ? InertSheetChangeSubscription.Instance
            : new WorkbookActivatedSubscription(events, handler);
    }

    /// <summary>
    /// Owns one activation-only connection: exactly one <c>WorkbookActivate</c> handler and one
    /// <c>WorkbookOpen</c> handler, both removed once on dispose (R5.26 D2).
    /// </summary>
    /// <remarks>
    /// The two events are deliberately separate from the snapshot-only
    /// <c>WorkbookStateSubscription</c>: deactivation and new-workbook creation must not reconcile,
    /// because the shared handler cannot tell which event fired and a switch would then run the
    /// release/protect cycle twice. Each handler is added and removed independently, so a failure on
    /// one does not strand the other.
    /// </remarks>
    private sealed class WorkbookActivatedSubscription : IDisposable
    {
        private readonly Excel.AppEvents_Event _events;
        private Action? _handler;
        private Excel.AppEvents_WorkbookActivateEventHandler? _onWorkbookActivate;
        private Excel.AppEvents_WorkbookOpenEventHandler? _onWorkbookOpen;
        private bool _activateAttached;
        private bool _openAttached;
        private bool _disposed;

        internal WorkbookActivatedSubscription(Excel.AppEvents_Event events, Action handler)
        {
            _events = events;
            _handler = handler;
            _onWorkbookActivate = _ => Invoke();
            _onWorkbookOpen = _ => Invoke();

            // CA1031: attaching to a live Excel object can fail (busy host, object in teardown,
            // refused COM connection). A failed connection degrades to no open-time reconcile; the
            // explicit Refresh remains the recovery, so this must not fail the add-in load.
#pragma warning disable CA1031
            try
            {
                _events.WorkbookActivate += _onWorkbookActivate;
                _activateAttached = true;
                _events.WorkbookOpen += _onWorkbookOpen;
                _openAttached = true;
            }
            catch
            {
                Dispose();
            }
#pragma warning restore CA1031
        }

        private void Invoke()
        {
            if (_disposed)
            {
                return;
            }

            // CA1031: the notification degrades to none rather than surfacing as a host error.
#pragma warning disable CA1031
            try
            {
                _handler?.Invoke();
            }
            catch
            {
                // Intentionally empty: the activation notification is skipped.
            }
#pragma warning restore CA1031
        }

        public void Dispose()
        {
            // Callbacks stay disabled after the first disposal, and each removal is attempted once:
            // a second Dispose is a no-op rather than a retry, so an event source that already
            // dropped the handler is never asked to drop it twice.
            _disposed = true;
            DetachActivate();
            DetachOpen();
            _handler = null;
        }

        private void DetachActivate()
        {
            Excel.AppEvents_WorkbookActivateEventHandler? handler = _onWorkbookActivate;
            _onWorkbookActivate = null;
            if (!_activateAttached)
            {
                return;
            }

            _activateAttached = false;

            // CA1031: teardown must never throw into Excel.
#pragma warning disable CA1031
            try
            {
                if (handler is not null)
                {
                    _events.WorkbookActivate -= handler;
                }
            }
            catch
            {
                // Intentionally empty: see the teardown rationale above.
            }
#pragma warning restore CA1031
        }

        private void DetachOpen()
        {
            Excel.AppEvents_WorkbookOpenEventHandler? handler = _onWorkbookOpen;
            _onWorkbookOpen = null;
            if (!_openAttached)
            {
                return;
            }

            _openAttached = false;

            // CA1031: teardown must never throw into Excel.
#pragma warning disable CA1031
            try
            {
                if (handler is not null)
                {
                    _events.WorkbookOpen -= handler;
                }
            }
            catch
            {
                // Intentionally empty: see the teardown rationale above.
            }
#pragma warning restore CA1031
        }
    }

    /// <summary>
    /// Owns one application-level <c>SheetActivate</c> connection. The activated
    /// sheet argument is deliberately ignored: the subscriber re-reads the
    /// workbook, which is the only authority on what the active sheet contains
    /// (R5.16b, ADR-0058).
    /// </summary>
    private sealed class SheetActivateSubscription : IDisposable
    {
        private readonly Excel.AppEvents_Event _events;
        private Action? _handler;
        private Excel.AppEvents_SheetActivateEventHandler? _onSheetActivate;
        private bool _disposed;

        internal SheetActivateSubscription(Excel.AppEvents_Event events, Action handler)
        {
            _events = events;
            _handler = handler;
            _onSheetActivate = OnSheetActivate;

#pragma warning disable CA1031
            try
            {
                _events.SheetActivate += _onSheetActivate;
            }
            catch
            {
                _disposed = true;
                _handler = null;
                _onSheetActivate = null;
            }
#pragma warning restore CA1031
        }

        private void OnSheetActivate(object sheetObject)
        {
            if (_disposed)
            {
                return;
            }

#pragma warning disable CA1031
            try
            {
                _handler?.Invoke();
            }
            catch
            {
                // A failed activation notification is skipped; it must not
                // escape the Excel event dispatcher.
            }
#pragma warning restore CA1031
        }

        public void Dispose()
        {
            if (_onSheetActivate is null)
            {
                return;
            }

            _disposed = true;
#pragma warning disable CA1031
            try
            {
                _events.SheetActivate -= _onSheetActivate;
                _onSheetActivate = null;
                _handler = null;
            }
            catch
            {
                // Teardown must never throw into Excel.
            }
#pragma warning restore CA1031
        }
    }

    /// <summary>
    /// Owns one application-level SheetChange connection and reports the event
    /// target using a workbook/sheet-qualified A1 address. The target and sheet
    /// COM objects are Excel-owned roots and are never force-released.
    /// </summary>
    private sealed class SheetChangeSubscription : IDisposable
    {
        private readonly Excel.AppEvents_Event _events;
        private Action<string?>? _handler;
        private Excel.AppEvents_SheetChangeEventHandler? _onSheetChange;
        private bool _disposed;

        internal SheetChangeSubscription(Excel.AppEvents_Event events, Action<string?> handler)
        {
            _events = events;
            _handler = handler;
            _onSheetChange = OnSheetChange;

#pragma warning disable CA1031
            try
            {
                _events.SheetChange += _onSheetChange;
            }
            catch
            {
                _disposed = true;
                _handler = null;
                _onSheetChange = null;
            }
#pragma warning restore CA1031
        }

        private void OnSheetChange(object sheetObject, Excel.Range target)
        {
            if (_disposed || sheetObject is not Excel.Worksheet worksheet)
            {
                return;
            }

#pragma warning disable CA1031
            try
            {
                Excel.Workbook workbook = (Excel.Workbook)worksheet.Parent;
                string qualifiedSheet = workbook.Name + "|" + worksheet.Name;
                string address = target.Address;
                _handler?.Invoke(qualifiedSheet + "!" + address);
            }
            catch
            {
                // A failed address probe is ignored; it must not escape the
                // Excel event dispatcher or schedule a refresh for unknown data.
            }
#pragma warning restore CA1031
        }

        public void Dispose()
        {
            if (_onSheetChange is null)
            {
                return;
            }

            _disposed = true;
#pragma warning disable CA1031
            try
            {
                _events.SheetChange -= _onSheetChange;
                _onSheetChange = null;
                _handler = null;
            }
            catch
            {
                // Teardown must never throw into Excel. Retain the delegate so
                // another Dispose call can retry detaching the live connection.
            }
#pragma warning restore CA1031
        }
    }

    /// <summary>
    /// The one owned resource: the event connection. It adds exactly one handler
    /// to the two snapshot-only workbook-state events and removes exactly those
    /// instances. <c>WorkbookActivate</c> is not attached here: activation has its
    /// own subscription (R5.26 D2, review F1), so one activation never runs this
    /// handler. Callbacks are disabled by the first dispose; a removal that
    /// failed keeps its delegate so a later <see cref="Dispose"/> can retry it.
    /// </summary>
    /// <param name="events">The Excel application event interface (a shared root; not owned).</param>
    /// <param name="handler">The subscriber's change handler.</param>
    private sealed class WorkbookStateSubscription(Excel.AppEvents_Event events, Action handler)
        : IDisposable, IWorkbookStateSubscriptionStatus
    {
        private Excel.AppEvents_WorkbookDeactivateEventHandler? _onWorkbookDeactivate;
        private Excel.AppEvents_NewWorkbookEventHandler? _onNewWorkbook;
        private bool _disposed;
        private EventHandlerState _workbookDeactivateState = EventHandlerState.Detached;
        private EventHandlerState _newWorkbookState = EventHandlerState.Detached;

        /// <inheritdoc />
        public EventHandlerState WorkbookDeactivateState => _workbookDeactivateState;

        /// <inheritdoc />
        public EventHandlerState NewWorkbookState => _newWorkbookState;

        /// <inheritdoc />
        public bool AllDetached =>
            _workbookDeactivateState == EventHandlerState.Detached
            && _newWorkbookState == EventHandlerState.Detached;

        /// <summary>
        /// Attaches the two snapshot-only handlers. A failure degrades to "no automatic
        /// invalidation" and detaches whatever was already attached, so the
        /// subscription stays inert rather than half-connected.
        /// </summary>
        internal void Attach()
        {
            // CA1031: attaching to a live Excel object can fail (busy host,
            // object in teardown, refused COM connection). The Ribbon state
            // service still works with command-driven invalidation, so this
            // degrades instead of throwing into AutoOpen.
#pragma warning disable CA1031
            try
            {
                _onWorkbookDeactivate = _ => Invoke();
                _onNewWorkbook = _ => Invoke();

                events.WorkbookDeactivate += _onWorkbookDeactivate;
                _workbookDeactivateState = EventHandlerState.Attached;
                events.NewWorkbook += _onNewWorkbook;
                _newWorkbookState = EventHandlerState.Attached;
            }
            catch
            {
                Dispose();
            }
#pragma warning restore CA1031
        }

        /// <summary>
        /// Invokes the subscriber's handler. The production handler is
        /// non-throwing by contract; this guard is defence in depth so a
        /// misbehaving handler cannot escape into Excel's event dispatch.
        /// </summary>
        private void Invoke()
        {
            if (_disposed)
            {
                return;
            }

            // CA1031: see the attach rationale above — the notification degrades
            // to none rather than surfacing as a host error dialog.
#pragma warning disable CA1031
            try
            {
                handler();
            }
            catch
            {
                // Intentionally empty: the change notification is skipped.
            }
#pragma warning restore CA1031
        }

        /// <inheritdoc />
        public void Dispose()
        {
            // Callbacks stay disabled after the first disposal (the handler
            // guard reads _disposed), but teardown itself is re-enterable so a
            // later Dispose retries a removal that previously failed.
            _disposed = true;

            // CA1031: teardown runs from AutoClose and must never throw into
            // Excel. Each removal is attempted independently so a failure on one
            // event does not prevent the remaining removals, and a failed removal
            // is recorded as DetachFailed rather than reported as a success.
            Detach(
                ref _workbookDeactivateState,
                () =>
                {
                    if (_onWorkbookDeactivate is not null)
                    {
                        events.WorkbookDeactivate -= _onWorkbookDeactivate;
                    }
                });

            Detach(
                ref _newWorkbookState,
                () =>
                {
                    if (_onNewWorkbook is not null)
                    {
                        events.NewWorkbook -= _onNewWorkbook;
                    }
                });

            // Drop only the delegates whose handler is now detached. A delegate
            // whose removal failed is retained so a later Dispose can retry the
            // removal; the recorded DetachFailed state stays the honest signal
            // that the event source may still hold the handler.
            Release(ref _onWorkbookDeactivate, _workbookDeactivateState);
            Release(ref _onNewWorkbook, _newWorkbookState);
        }

        /// <summary>
        /// Clears a delegate reference once its handler is detached, so the
        /// handler is not kept alive after teardown. A delegate that is still
        /// attached or whose removal failed is retained for a retry.
        /// </summary>
        /// <typeparam name="TDelegate">The COM event delegate type.</typeparam>
        /// <param name="handler">The delegate reference, cleared in place.</param>
        /// <param name="state">The handler's recorded state.</param>
        private static void Release<TDelegate>(ref TDelegate? handler, EventHandlerState state)
            where TDelegate : Delegate
        {
            if (state == EventHandlerState.Detached)
            {
                handler = null;
            }
        }

        /// <summary>
        /// Removes one handler and records the outcome. A handler that was never
        /// attached stays <see cref="EventHandlerState.Detached"/>; a removal that
        /// throws becomes <see cref="EventHandlerState.DetachFailed"/> and never
        /// throws out of <see cref="Dispose"/>.
        /// </summary>
        /// <param name="state">The handler's state, updated in place.</param>
        /// <param name="remove">The removal action.</param>
        private static void Detach(ref EventHandlerState state, Action remove)
        {
            if (state == EventHandlerState.Detached)
            {
                return;
            }

            state = EventHandlerState.Detaching;

            // CA1031: see the teardown rationale in Dispose.
#pragma warning disable CA1031
            try
            {
                remove();
                state = EventHandlerState.Detached;
            }
            catch
            {
                // The removal genuinely failed; reporting Detached here would make
                // a leaked event connection look like a clean teardown.
                state = EventHandlerState.DetachFailed;
            }
#pragma warning restore CA1031
        }
    }

    /// <summary>
    /// Reads the running Excel build once, or null when the object is not an
    /// Excel application or the host refuses the read (R9.2). The interop cast
    /// lives here because the Office project is the sanctioned interop boundary;
    /// the AddIn keeps its structured-record probe interop-free.
    /// </summary>
    /// <param name="application">The Excel application object, or null.</param>
    /// <returns>The build, or null.</returns>
    public static int? TryReadBuild(object? application)
    {
        if (application is not Excel.Application excel)
        {
            return null;
        }

        // CA1031: the probe runs during AutoOpen against a host that may be in an
        // early-load or teardown state. The build is diagnostic-only, so any
        // failure degrades to "unknown" and must never propagate into Excel.
#pragma warning disable CA1031
        try
        {
            return excel.Build;
        }
        catch
        {
            return null;
        }
#pragma warning restore CA1031
    }

    /// <summary>
    /// The subscription returned when no application object is available. It is
    /// already inert, so callers need no special case.
    /// </summary>
    private sealed class InertSubscription : IDisposable, IWorkbookStateSubscriptionStatus
    {
        private InertSubscription()
        {
        }

        /// <summary>Gets the shared instance; the type holds no state.</summary>
        internal static InertSubscription Instance { get; } = new();

        /// <inheritdoc />
        public EventHandlerState WorkbookDeactivateState => EventHandlerState.Detached;

        /// <inheritdoc />
        public EventHandlerState NewWorkbookState => EventHandlerState.Detached;

        /// <inheritdoc />
        public bool AllDetached => true;

        /// <inheritdoc />
        public void Dispose()
        {
            // Intentionally empty: nothing was attached.
        }
    }
}
