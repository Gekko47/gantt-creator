using GanttCreator.Office;

namespace GanttCreator.AddIn.Tests;

/// <summary>A subscription that reports its first disposal and ignores later ones.</summary>
internal sealed class CountingSubscription(Action onDispose) : IDisposable
{
    private Action? _onDispose = onDispose;

    /// <inheritdoc />
    public void Dispose()
    {
        Action? onDispose = _onDispose;
        _onDispose = null;
        onDispose?.Invoke();
    }
}

/// <summary>
/// The shared substitute for <see cref="ISelectionIdentifier"/>.
/// </summary>
/// <remarks>
/// The ribbon test files each grew their own copy to set the reported facts and watch the one
/// subscription. Those copies differed only in which counters they kept, so this one keeps the
/// union: the facts, both counters, a refused subscribe, and a way to raise the change.
/// </remarks>
internal sealed class TestSelectionIdentifier : ISelectionIdentifier
{
    private Action? _handler;

    /// <summary>Gets or sets the facts <see cref="Identify"/> reports.</summary>
    public SelectionFacts Facts { get; set; } = SelectionFacts.None;

    /// <summary>Gets how many selection subscriptions were made.</summary>
    public int SubscribeCount { get; private set; }

    /// <summary>Gets how many selection subscriptions were disposed.</summary>
    public int DisposeCount { get; private set; }

    /// <summary>Gets or sets whether <see cref="SubscribeSelectionChanged"/> throws.</summary>
    public bool RefuseSubscribe { get; set; }

    /// <inheritdoc />
    public SelectionFacts Identify() => Facts;

    /// <inheritdoc />
    public IDisposable SubscribeSelectionChanged(Action handler)
    {
        ArgumentNullException.ThrowIfNull(handler);
        SubscribeCount++;
        if (RefuseSubscribe)
        {
            throw new InvalidOperationException("the host refused the connection");
        }

        _handler = handler;
        return new CountingSubscription(() =>
        {
            _handler = null;
            DisposeCount++;
        });
    }

    /// <summary>Raises one selection change, as Excel would.</summary>
    public void RaiseSelectionChanged() => _handler?.Invoke();
}

/// <summary>
/// The shared substitute for <see cref="IExcelApplicationAdapter"/>.
/// </summary>
/// <remarks>
/// Every member the AddIn calls is here, with a settable fact, an observable counter, and a
/// captured handler a test can raise. The seven hand-written copies that preceded this one each
/// grew their own subset, so one interface change meant seven edits; a file that needs different
/// behaviour sets a property instead of writing another fake.
/// </remarks>
internal sealed class TestExcelApplicationAdapter : IExcelApplicationAdapter
{
    private readonly List<string> _statusBarMessages = [];

    // The real adapter routes WorkbookActivate to the activation-only subscription and
    // WorkbookDeactivate/NewWorkbook to the snapshot subscription (R5.26 D2, review F1).
    // Modelling the EVENTS here makes one activation one delivery: a test cannot pass by
    // raising two independent sinks that production never raises together.
    private readonly List<Action> _workbookDeactivateHandlers = [];
    private readonly List<Action> _newWorkbookHandlers = [];
    private readonly List<Action> _workbookActivateHandlers = [];
    private readonly List<Action> _workbookOpenHandlers = [];
    private Action? _sheetActivatedHandler;
    private Action<string?>? _sheetChangedHandler;

    /// <summary>Gets or sets the answer <see cref="HasActiveWorkbook"/> gives.</summary>
    public bool? ActiveWorkbook { get; set; } = true;

    /// <summary>Gets or sets the answer <see cref="IsStatusBarVisible"/> gives.</summary>
    public bool? StatusBarVisible { get; set; } = true;

    /// <summary>Gets or sets the folder <see cref="ActiveWorkbookFolder"/> reports.</summary>
    public string? WorkbookFolder { get; set; }

    /// <summary>Gets or sets whether <see cref="HasActiveWorkbook"/> throws, as a failed COM probe would.</summary>
    public bool ThrowOnHasActiveWorkbook { get; set; }

    /// <summary>Gets or sets whether <see cref="SubscribeWorkbookStateChanged"/> throws.</summary>
    public bool RefuseWorkbookStateSubscribe { get; set; }

    /// <summary>Gets or sets whether <see cref="SubscribeWorkbookActivated"/> throws.</summary>
    public bool RefuseWorkbookActivatedSubscribe { get; set; }

    /// <summary>Gets or sets whether <see cref="SubscribeSheetActivated"/> throws.</summary>
    public bool RefuseSheetActivationSubscribe { get; set; }

    /// <summary>Gets or sets whether disposing the workbook-state subscription throws.</summary>
    public bool ThrowOnWorkbookStateDispose { get; set; }

    /// <summary>Gets how many times the workbook fact was read.</summary>
    public int ActiveWorkbookReads { get; private set; }

    /// <summary>Gets how many workbook-state subscriptions were made.</summary>
    public int WorkbookStateSubscribeCount { get; private set; }

    /// <summary>Gets how many workbook-state subscriptions were disposed.</summary>
    public int WorkbookStateDisposeCount { get; private set; }

    /// <summary>Gets how many activation-only subscriptions were made.</summary>
    public int WorkbookActivatedSubscribeCount { get; private set; }

    /// <summary>Gets how many activation-only subscriptions were disposed.</summary>
    public int WorkbookActivatedDisposeCount { get; private set; }

    /// <summary>Gets how many sheet-activation subscriptions were made.</summary>
    public int SheetActivationSubscribeCount { get; private set; }

    /// <summary>Gets how many sheet-activation subscriptions were disposed.</summary>
    public int SheetActivationDisposeCount { get; private set; }

    /// <summary>Gets how many times the status bar was cleared.</summary>
    public int ClearStatusBarCount { get; private set; }

    /// <summary>Gets the messages written to the status bar, in order.</summary>
    public IReadOnlyList<string> StatusBarMessages => _statusBarMessages;

    /// <inheritdoc />
    public bool? HasActiveWorkbook()
    {
        ActiveWorkbookReads++;
        return ThrowOnHasActiveWorkbook
            ? throw new InvalidOperationException("the workbook probe failed")
            : ActiveWorkbook;
    }

    /// <inheritdoc />
    public string? ActiveWorkbookFolder() => WorkbookFolder;

    /// <inheritdoc />
    public bool? IsStatusBarVisible() => StatusBarVisible;

    /// <inheritdoc />
    public void ShowStatusBar(string message) => _statusBarMessages.Add(message);

    /// <inheritdoc />
    public void ClearStatusBar() => ClearStatusBarCount++;

    /// <inheritdoc />
    public IDisposable SubscribeSheetChanged(Action<string?> handler)
    {
        ArgumentNullException.ThrowIfNull(handler);
        _sheetChangedHandler = handler;
        return new CountingSubscription(() => _sheetChangedHandler = null);
    }

    /// <inheritdoc />
    public IDisposable SubscribeWorkbookStateChanged(Action handler)
    {
        ArgumentNullException.ThrowIfNull(handler);
        WorkbookStateSubscribeCount++;
        if (RefuseWorkbookStateSubscribe)
        {
            throw new InvalidOperationException("the host refused the connection");
        }

        _workbookDeactivateHandlers.Add(handler);
        _newWorkbookHandlers.Add(handler);
        return new CountingSubscription(() =>
        {
            _ = _workbookDeactivateHandlers.Remove(handler);
            _ = _newWorkbookHandlers.Remove(handler);
            WorkbookStateDisposeCount++;
            if (ThrowOnWorkbookStateDispose)
            {
                throw new InvalidOperationException("the detach failed");
            }
        });
    }

    /// <inheritdoc />
    public IDisposable SubscribeWorkbookActivated(Action handler)
    {
        ArgumentNullException.ThrowIfNull(handler);
        WorkbookActivatedSubscribeCount++;
        if (RefuseWorkbookActivatedSubscribe)
        {
            throw new InvalidOperationException("the host refused the connection");
        }

        _workbookActivateHandlers.Add(handler);
        _workbookOpenHandlers.Add(handler);
        return new CountingSubscription(() =>
        {
            _ = _workbookActivateHandlers.Remove(handler);
            _ = _workbookOpenHandlers.Remove(handler);
            WorkbookActivatedDisposeCount++;
        });
    }

    /// <inheritdoc />
    public IDisposable SubscribeSheetActivated(Action handler)
    {
        ArgumentNullException.ThrowIfNull(handler);
        SheetActivationSubscribeCount++;
        if (RefuseSheetActivationSubscribe)
        {
            throw new InvalidOperationException("the host refused the connection");
        }

        _sheetActivatedHandler = handler;
        return new CountingSubscription(() =>
        {
            _sheetActivatedHandler = null;
            SheetActivationDisposeCount++;
        });
    }

    /// <summary>Raises one snapshot-only workbook-state change, as Excel would.</summary>
    public void RaiseWorkbookStateChanged() => Raise(_workbookDeactivateHandlers);

    /// <summary>
    /// Raises one <c>WorkbookActivate</c>, as Excel would. The fixed adapter attaches only the
    /// activation-only subscription to this event, so this is exactly one delivery (review F5).
    /// </summary>
    public void RaiseWorkbookActivated() => Raise(_workbookActivateHandlers);

    /// <summary>Raises one <c>WorkbookOpen</c>, as Excel would.</summary>
    public void RaiseWorkbookOpened() => Raise(_workbookOpenHandlers);

    /// <summary>
    /// Raises one deactivation through the shared handler only, so a test can prove the
    /// activation-only path ignores it.
    /// </summary>
    public void RaiseWorkbookDeactivated() => Raise(_workbookDeactivateHandlers);

    /// <summary>
    /// Raises one new-workbook event through the shared handler only, so a test can prove the
    /// activation-only path ignores it.
    /// </summary>
    public void RaiseNewWorkbook() => Raise(_newWorkbookHandlers);

    /// <summary>Raises one sheet activation, as Excel would.</summary>
    public void RaiseSheetActivated() => _sheetActivatedHandler?.Invoke();

    /// <summary>Raises one worksheet cell change, as Excel would.</summary>
    /// <param name="address">The qualified address Excel reports.</param>
    public void RaiseSheetChanged(string? address) => _sheetChangedHandler?.Invoke(address);

    private static void Raise(List<Action> handlers)
    {
        // A snapshot, so a handler that disposes its own subscription cannot mutate the set
        // being enumerated.
        foreach (Action handler in handlers.ToArray())
        {
            handler();
        }
    }
}
