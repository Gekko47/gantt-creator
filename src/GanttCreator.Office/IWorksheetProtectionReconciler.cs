using GanttCreator.Core;

namespace GanttCreator.Office;

/// <summary>
/// Reconciles the add-in's own worksheet protection when a workbook opens or a chart is entered
/// (R5.26, ADR-0055).
/// </summary>
/// <remarks>
/// <para>
/// <b>Office-only, and injected.</b> The reconciler mutates worksheet protection through the
/// protection port, so it cannot live in <c>Core</c>. It is also never a static call over
/// <c>ExcelDnaUtil.Application</c>: the AddIn tests substitute an inert implementation, so a test
/// that raises a workbook event can never release or re-protect the developer's live workbook
/// (review finding 6).
/// </para>
/// <para>
/// <b>One cycle, success-gated.</b> The only host writes the implementation performs are
/// <c>Read</c>, <c>Unprotect</c> and <c>Protect(repairCells: true)</c>. It takes no shape-lock port,
/// so no shape can be read, created, moved or locked on the open path.
/// </para>
/// </remarks>
public interface IWorksheetProtectionReconciler
{
    /// <summary>
    /// Adopts one chart's passwordless protection as the add-in's own, when the workbook asks for
    /// it and the host permits the cycle.
    /// </summary>
    /// <param name="chart">The active chart, or <see langword="null"/> when none resolves.</param>
    /// <param name="protects">The parsed <c>ProtectGanttSheet</c> switch for that chart.</param>
    /// <returns>
    /// <see langword="true"/> only when the sheet was released and re-protected successfully and
    /// the chart is now armed and owned; otherwise <see langword="false"/>.
    /// </returns>
    /// <remarks>
    /// <see langword="false"/> means "not adopted", never "error": a refusal is an expected workbook
    /// condition (a marker off, an unreadable sheet, a password, an already-armed chart) and must
    /// not throw into the Excel event dispatcher.
    /// </remarks>
    bool TryAdopt(GanttChartRef? chart, bool protects);
}
