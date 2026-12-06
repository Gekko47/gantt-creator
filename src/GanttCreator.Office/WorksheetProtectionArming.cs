using GanttCreator.Core;

namespace GanttCreator.Office;

/// <summary>
/// The policy that applies the add-in's own protection to the Gantt worksheet, once per session
/// (ADR-0055).
/// </summary>
/// <remarks>
/// <para>
/// <b>Why this is its own type rather than a method on the orchestrator.</b> It is the one place in
/// the add-in that mutates protection state, and the architecture gate's rule is that a file holding
/// raw workbook mutations is an adapter that must be classified. Keeping the calls here means the
/// orchestrator stays a pipeline — it contains no mutation pattern of its own — and this file is
/// declared as the protection-control exception for the reason below.
/// </para>
/// <para>
/// <b>It deliberately does not consult <see cref="IWorksheetProtectionGuard"/>.</b> The guard refuses
/// a protected worksheet, and the whole job here is to recover exactly that state: a sheet protected
/// in an earlier session, whose <c>UserInterfaceOnly</c> did not survive the reopen, must be released
/// and protected again before anything else can write. A guard-first rule would make the recovery
/// unreachable. This is the same declared exception recorded for
/// <see cref="ExcelWorksheetProtectionPort"/>.
/// </para>
/// <para>
/// It touches COM only through the two ports it is given, so the policy — order, idempotence,
/// release-on-opt-out, and the decision not to refuse the refresh — is contract-testable without a
/// host.
/// </para>
/// <para>
/// The optional <c>preferences</c> argument supplies the user's two protection toggles, defaulting to
/// <see cref="ProtectionPreferences.Shared"/>. Arming reads only <c>ChartLocked</c>: it must not take
/// back a chart the user has released.
/// </para>
/// </remarks>
public sealed class WorksheetProtectionArming(
    IWorksheetProtectionPort port,
    IShapeWritePort shapeWriter,
    ProtectionArmingState state,
    Action<string>? trace = null,
    IProtectionPreferenceSource? preferences = null)
{
    private readonly IWorksheetProtectionPort _port = port ?? throw new ArgumentNullException(nameof(port));
    private readonly IShapeWritePort _shapeWriter = shapeWriter ?? throw new ArgumentNullException(nameof(shapeWriter));
    private readonly ProtectionArmingState _state = state ?? throw new ArgumentNullException(nameof(state));
    private readonly Action<string>? _trace = trace;

    /// <summary>
    /// The user's toggles. Read here for one reason: arming used to lock every owned shape
    /// unconditionally, which would undo a CHART unlock on the very next refresh. The chart toggle is
    /// the user's decision and outlives a refresh; the cell toggle does not matter to arming, because
    /// it changes only what <c>Protect</c> is called with, not what is written before it.
    /// </summary>
    private readonly IProtectionPreferenceSource _preferences = preferences ?? ProtectionPreferences.Shared;

    /// <summary>Gets whether the add-in's protection is already in force on the default chart.</summary>
    public bool IsArmed => _state.IsArmed;

    /// <summary>Gets whether the add-in's protection is already in force on one chart.</summary>
    /// <param name="chart">The chart, or <see langword="null"/> for the default chart.</param>
    /// <returns><see langword="true"/> when that chart's protection is the add-in's.</returns>
    /// <remarks>
    /// The refresh claims ownership of the sheet's protection only when this is true: a protected
    /// sheet the add-in has not armed is the user's, and the existing `TargetProtected` refusal is
    /// the right answer for it. Keyed by chart because one sheet's arming says nothing about another.
    /// </remarks>
    public bool IsArmedFor(GanttChartRef? chart) =>
        _state.IsArmedFor(ProtectionArmingState.ArmingKeyFor(chart));

    /// <summary>
    /// Applies the add-in's own protection when the workbook asks for it, or releases it when the
    /// workbook has opted out and it was armed.
    /// </summary>
    /// <param name="protects">Whether the configuration the refresh already read asks for it.</param>
    /// <param name="chart">The chart whose sheet is armed, or <see langword="null"/> for the default chart.</param>
    /// <remarks>
    /// <para>
    /// The order is <b>read → release (if protected) → lock the shapes → record armed</b>. The release
    /// is required because <c>UserInterfaceOnly</c> is not persisted, so a sheet protected in an
    /// earlier session still refuses this add-in's writes; the lock runs after it because the shape
    /// writer's own guard refuses a protected sheet, and this is the only moment shapes created
    /// before ADR-0055 can be reached.
    /// </para>
    /// <para>
    /// <b>Arming is success-gated, and success is observed.</b> The chart is marked armed only after
    /// the sheet was read and either was already unprotected or was released and then re-read as
    /// unprotected. <c>Unprotect</c> returning without raising is not proof: the live host can return
    /// while the sheet stays protected (R5.26 gate, 2026-12-06). An unreadable sheet records
    /// nothing, and a refused or unobserved release — typically a password this add-in does not
    /// have — records nothing and leaves the chart unarmed, so the guard keeps the actionable
    /// <c>TargetProtected</c> refusal instead of authorising a write against protection the add-in
    /// cannot release.
    /// </para>
    /// <para>
    /// <b>Arming deliberately ends with the sheet RELEASED.</b> Measured live: a protected sheet
    /// refuses shape creation, shape movement and row insertion, so protecting here would stop the
    /// very write the arming exists to enable. <see cref="WorksheetProtectionWindow"/> re-applies the
    /// protection when the write phase ends, which is also what makes the sheet locked again between
    /// refreshes.
    /// </para>
    /// <para>
    /// Nothing here refuses the refresh: a protection write the host rejects loses the lock, not the
    /// chart. An opt-out after the sheet was armed releases it and clears the state, because the
    /// sheet is then the user's to manage.
    /// </para>
    /// </remarks>
    public void Arm(bool protects, GanttChartRef? chart = null)
    {
        GanttChartId key = ProtectionArmingState.ArmingKeyFor(chart);

        if (!protects)
        {
            if (_state.IsArmedFor(key))
            {
                Record(_port.Unprotect(chart), "release");
                _state.InvalidateFor(key);
            }

            return;
        }

        if (_state.IsArmedFor(key))
        {
            return;
        }

        WorksheetProtectionState? live = _port.Read(chart);

        // Recorded because a live failure is otherwise indistinguishable from "the feature is off":
        // these are the facts that decide whether the write phase can proceed, and none of them was
        // visible in the log before.
        _trace?.Invoke(
            "gantt.protection arm contents=" + (live?.ContentsProtected.ToString() ?? "unknown") +
            " shapes=" + (live?.ShapesProtected.ToString() ?? "unknown"));

        if (live is null)
        {
            // The sheet cannot be read, so the add-in cannot prove it holds the protection. Claiming
            // arming here would authorise the write phase over a state that was never observed.
            _state.InvalidateFor(key);
            _trace?.Invoke("gantt.protection arm refused=WorksheetMissing");
            return;
        }

        if (live.ContentsProtected || live.ShapesProtected)
        {
            ProtectionWriteOutcome released = _port.Unprotect(chart);
            Record(released, "reprotect");

            // Success must be OBSERVED, not inferred from Unprotect not throwing. The live host
            // (R5.26 gate, 2026-12-06) returned without raising while the sheet stayed protected.
            // A release that leaves either flag set is a refusal: no lock and no arming.
            if (released.Succeeded)
            {
                WorksheetProtectionState? observed = _port.Read(chart);
                if (!ProtectionReleaseObservation.IsReleased(observed))
                {
                    _state.InvalidateFor(key);
                    _trace?.Invoke(
                        "gantt.protection arm not-owned reason=release-unobserved observed="
                        + ProtectionReleaseObservation.Describe(observed));
                    return;
                }
            }
            else
            {
                // A password this add-in does not have, or another host refusal. The protection
                // stays the user's; claiming it would turn the actionable TargetProtected refusal
                // into a host error halfway through the write.
                _state.InvalidateFor(key);
                _trace?.Invoke("gantt.protection arm not-owned reason=release-refused");
                return;
            }
        }

        if (_preferences.ChartLocked)
        {
            Record(_shapeWriter.LockOwnedShapes(), "lock");
        }
        else
        {
            // The user has released the chart on purpose. Re-locking here would undo that on the next
            // refresh, which is exactly the "it locks itself again" behaviour the toggle exists to end.
            _trace?.Invoke("gantt.protection lock skipped chartLocked=False");
        }

        // No Protect here, on purpose: the window that wraps the write phase re-applies it. See the
        // remarks above and the measured table in ADR-0055.
        _state.MarkArmedFor(key);
        _trace?.Invoke("gantt.protection armed");
    }

    /// <summary>Records a protection write that did not succeed, or nothing when it did.</summary>
    /// <param name="outcome">The typed result of the write.</param>
    /// <param name="step">The step name, for example <c>protect</c>.</param>
    private void Record(ProtectionWriteOutcome outcome, string step)
    {
        if (outcome.Refusal is { } refusal)
        {
            _trace?.Invoke("gantt.protection " + step + " refused=" + refusal);
        }
    }

    /// <summary>Records a shape-lock sweep that did not succeed, or nothing when it did.</summary>
    /// <param name="outcome">The typed result of the sweep.</param>
    /// <param name="step">The step name, for example <c>lock</c>.</param>
    private void Record(ShapeWriteOutcome outcome, string step)
    {
        if (outcome.Refusal is { } refusal)
        {
            _trace?.Invoke("gantt.protection " + step + " refused=" + refusal);
        }
    }
}
