using GanttCreator.Core;

namespace GanttCreator.Office;

/// <summary>
/// Records which charts the add-in has already protected with its own settings in this Excel
/// session (ADR-0055, ADR-0078 D7).
/// </summary>
/// <remarks>
/// <para>
/// <b>Why an object rather than a field on the orchestrator.</b> The live composition builds a
/// new <see cref="GanttRefreshOrchestrator"/> for every refresh, so a field would be
/// <see langword="false"/> on every pass and the arming would re-run each time — an
/// <c>Unprotect</c> plus a <c>Protect</c> per automatic refresh, which is exactly the extra step
/// the owner ruled out. This object outlives the orchestrator and carries the fact across passes.
/// </para>
/// <para>
/// <b>Why keyed by chart.</b> Arming releases the sheet, locks its shapes and leaves it released
/// for the write phase, so the fact "this protection is ours" is a fact about ONE sheet. A single
/// session flag made a pass on the second chart see the first chart's arming, skip its own, and
/// then meet protection the add-in never armed — which the guard correctly refuses. Each chart now
/// carries its own fact, keyed by <see cref="GanttChartId"/>; a <see langword="null"/> chart is the
/// default chart, so a one-chart workbook is unchanged.
/// </para>
/// <para>
/// <b>Why not "is this the same workbook" instead.</b> Excel exposes no property that says whether
/// <c>UserInterfaceOnly</c> is in force, and the worksheet proxy reached by one read is not
/// reference-equal to the one reached by the next, so there is no cheap identity to compare. The
/// arming is therefore a session fact that the add-in invalidates when the active workbook can have
/// changed, which is the only event that can make it wrong.
/// </para>
/// <para>
/// Mutable and explicitly shared, like <see cref="ProtectionOwnershipSource"/>. The set is touched
/// from the Excel main thread and from the refresh pipeline's own calls, so every access takes the
/// same lock; the operations are set membership on a handful of ids, so the cost is irrelevant.
/// </para>
/// </remarks>
public sealed class ProtectionArmingState
{
    private readonly Lock _gate = new();
    private readonly HashSet<GanttChartId> _armed = [];

    /// <summary>
    /// The Excel session's single arming memory, used by the live refresh composition.
    /// </summary>
    /// <remarks>
    /// The live composition builds a new orchestrator per refresh, so the memory has to be something
    /// that outlives it and something every refresh in the session shares. The add-in invalidates it
    /// when the active workbook changes, because the workbook the user switched to may be protected
    /// from an earlier session without <c>UserInterfaceOnly</c>.
    /// </remarks>
    public static ProtectionArmingState Shared { get; } = new();

    /// <summary>
    /// The arming bucket a chart's protection belongs to: its own id, or the default chart's.
    /// </summary>
    /// <param name="chart">The chart, or <see langword="null"/> for the default chart.</param>
    /// <returns>The id the arming set is keyed by.</returns>
    /// <remarks>
    /// <b>The one place the null-to-default rule lives.</b> Plan §16.11: a release window can cover a
    /// worksheet that has no chart — the add-in opens one over <c>_GanttCreatorConfig</c> — and that
    /// window's arming is the default chart's. Keeping the rule in a named function means a caller
    /// states which bucket it means instead of inheriting one from a default argument.
    /// </remarks>
    public static GanttChartId ArmingKeyFor(GanttChartRef? chart) =>
        chart?.Id ?? GanttChartId.Default;

    /// <summary>Gets whether the add-in has already protected the default chart this session.</summary>
    public bool IsArmed => IsArmedFor(GanttChartId.Default);

    /// <summary>Gets whether the add-in has already protected one chart this session.</summary>
    /// <param name="chart">The arming bucket, resolved through <see cref="ArmingKeyFor"/>.</param>
    /// <returns><see langword="true"/> when that chart's protection is the add-in's.</returns>
    public bool IsArmedFor(GanttChartId chart)
    {
        lock (_gate)
        {
            return _armed.Contains(chart);
        }
    }

    /// <summary>Records that the add-in's protection is in force on the default chart.</summary>
    public void MarkArmed() => MarkArmedFor(GanttChartId.Default);

    /// <summary>Records that the add-in's protection is in force on one chart.</summary>
    /// <param name="chart">The arming bucket, resolved through <see cref="ArmingKeyFor"/>.</param>
    /// <remarks>
    /// <para>
    /// Two callers, both success-gated. The refresh arm path calls it after a successful release
    /// (or an already-unprotected sheet), before the window's protect; the open-time reconcile calls
    /// it after a successful <see cref="IWorksheetProtectionPort.Protect"/>. A refused release or a
    /// refused protect never calls it, so the chart stays unarmed and the next refresh retries
    /// rather than assuming a lock that was never applied.
    /// </para>
    /// <para>
    /// The refresh path deliberately ends with the sheet RELEASED — its protect is applied by the
    /// write-phase window — so "armed" means "this protection is ours", not "a protect just ran".
    /// </para>
    /// </remarks>
    public void MarkArmedFor(GanttChartId chart)
    {
        lock (_gate)
        {
            _ = _armed.Add(chart);
        }
    }

    /// <summary>
    /// Records that the default chart's protection is no longer known to be in force.
    /// </summary>
    /// <remarks>
    /// Called when the user opts out of protection on that chart and by the unlock command. The cost
    /// of being wrong is one re-arm on the next refresh, so this errs towards invalidating.
    /// </remarks>
    public void Invalidate() => InvalidateFor(GanttChartId.Default);

    /// <summary>Records that one chart's protection is no longer known to be in force.</summary>
    /// <param name="chart">The arming bucket, resolved through <see cref="ArmingKeyFor"/>.</param>
    public void InvalidateFor(GanttChartId chart)
    {
        lock (_gate)
        {
            _ = _armed.Remove(chart);
        }
    }

    /// <summary>
    /// Forgets every chart's arming.
    /// </summary>
    /// <remarks>
    /// Called when the active workbook changes: the new workbook may be protected from an earlier
    /// session without <c>UserInterfaceOnly</c>, and its chart ids name charts this session has
    /// never protected.
    /// </remarks>
    public void InvalidateAll()
    {
        lock (_gate)
        {
            _armed.Clear();
        }
    }
}
