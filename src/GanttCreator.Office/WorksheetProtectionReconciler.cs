using GanttCreator.Core;

namespace GanttCreator.Office;

/// <summary>
/// Adopts a reopened workbook's passwordless worksheet protection as the add-in's own, one chart at
/// a time (R5.26, ADR-0055, ADR-0078 D7).
/// </summary>
/// <remarks>
/// <para>
/// <b>Why the cycle exists.</b> Excel persists <c>ProtectContents</c> and
/// <c>ProtectDrawingObjects</c> but not <c>UserInterfaceOnly</c>, so a sheet the add-in protected
/// before saving reopens fully protected and refuses the first command. The add-in can only re-apply
/// its own protection to an unprotected sheet, so the recovery is exactly one
/// <c>Read → Unprotect → Protect(repairCells: true)</c> cycle.
/// </para>
/// <para>
/// <b>Success-gated, and success is observed, like <see cref="WorksheetProtectionArming"/>.</b>
/// The chart is armed and owned only after the release is re-read as unprotected AND the protect
/// succeeded. A refused or unobserved release — typically a password the add-in does not have,
/// or a host that returns without raising while the sheet stays protected — and a refused protect
/// both leave the chart unarmed and unowned, so the guard keeps the actionable
/// <c>TargetProtected</c> refusal instead of authorising a write against protection the add-in
/// cannot control.
/// </para>
/// <para>
/// <b>No shape port and no render.</b> The type takes only the protection port and the two session
/// memories. It cannot read, create, move or lock a shape, and it never builds a scene or schedules
/// a refresh (ADR-0058: entering a chart may re-assert protection, but never renders).
/// </para>
/// <para>
/// <b>Per-chart, and idempotent.</b> Arming and ownership are keyed by the chart's id, so adopting
/// chart two leaves chart one untouched, and a second reconcile for an already-armed chart costs a
/// set lookup and makes no host call.
/// </para>
/// </remarks>
public sealed class WorksheetProtectionReconciler(
    IWorksheetProtectionPort port,
    ProtectionArmingState arming,
    ProtectionOwnershipSource ownership,
    Action<string>? trace = null) : IWorksheetProtectionReconciler
{
    private readonly IWorksheetProtectionPort _port =
        port ?? throw new ArgumentNullException(nameof(port));

    private readonly ProtectionArmingState _arming =
        arming ?? throw new ArgumentNullException(nameof(arming));

    private readonly ProtectionOwnershipSource _ownership =
        ownership ?? throw new ArgumentNullException(nameof(ownership));

    private readonly Action<string>? _trace = trace;

    /// <inheritdoc />
    public bool TryAdopt(GanttChartRef? chart, bool protects)
    {
        GanttChartId key = ProtectionArmingState.ArmingKeyFor(chart);

        if (!protects)
        {
            _trace?.Invoke("gantt.protection reconcile noop reason=marker-off");
            return false;
        }

        if (_arming.IsArmedFor(key))
        {
            // Entry is idempotent: re-entering a chart the session already adopted costs one set
            // lookup and no host call.
            _trace?.Invoke("gantt.protection reconcile noop reason=already-armed");
            return false;
        }

        // The whole cycle runs inside the same depth-nested window the commands use, so every exit
        // path after a successful release re-applies protection on the way out (review F2). Its
        // trace is suppressed because the reconcile owns the one diagnostic line per outcome.
        WorksheetProtectionWindow window = new(_port, _arming, chart, trace: null);
        using (window.Open(repairCells: true, releaseForeignProtection: true))
        {
            WorksheetProtectionState? live = window.ProtectionAtOpen;
            if (live is null)
            {
                // The sheet cannot be read, so the add-in cannot prove it holds the protection.
                // Claiming it here would authorise the next write over a state never observed.
                _trace?.Invoke("gantt.protection reconcile refused=WorksheetMissing");
                return false;
            }

            if (!live.ContentsProtected && !live.ShapesProtected)
            {
                // The user's sheet is already unprotected (or was unlocked deliberately). There is
                // nothing to release, and re-protecting would undo that choice.
                _trace?.Invoke("gantt.protection reconcile noop reason=not-protected");
                return false;
            }

            if (window.ReleaseOutcome is not { Succeeded: true })
            {
                // A password this add-in does not have, or another host refusal. The window never
                // released the sheet, so its close leaves the host's protection untouched.
                _ownership.Set(false, chart);
                _trace?.Invoke(
                    "gantt.protection reconcile refused="
                    + (window.ReleaseOutcome?.Refusal ?? ProtectionWriteRefusal.HostRejected)
                    + " step=release");
                return false;
            }

            // Success must be OBSERVED, not inferred from Unprotect not throwing. The live host
            // (R5.26 gate, 2026-12-06) returned from Unprotect without raising while the sheet
            // stayed protected. Re-read the two flags: any remaining protection is a host refusal,
            // and the chart must stay unowned so the guard keeps the actionable TargetProtected
            // answer. The window released, so its close re-protects on this exit path too.
            WorksheetProtectionState? observed = _port.Read(chart);
            if (!ProtectionReleaseObservation.IsReleased(observed))
            {
                _ownership.Set(false, chart);
                _trace?.Invoke(
                    "gantt.protection reconcile refused=" + ProtectionWriteRefusal.HostRejected
                    + " step=release observed=" + ProtectionReleaseObservation.Describe(observed));
                return false;
            }

            // Observed release. Claim the cycle now; the close applies the protect, and a refused
            // protect invalidates the claim before this method returns.
            _arming.MarkArmedFor(key);
            _ownership.Set(true, chart);
        }

        if (window.CloseOutcome is { Succeeded: true })
        {
            _trace?.Invoke("gantt.protection reconcile adopted chart=" + key.Value);
            return true;
        }

        // The sheet is now released but not protected by the add-in. Claiming either fact would
        // describe a state the host refused, so clear both memories (the window does too, from F4)
        // and record the one protect-refusal line.
        _ownership.Set(false, chart);
        _arming.InvalidateFor(key);
        _trace?.Invoke(
            "gantt.protection reconcile refused="
            + (window.CloseOutcome?.Refusal ?? ProtectionWriteRefusal.HostRejected)
            + " step=protect");
        return false;
    }
}
