using GanttCreator.Core;

namespace GanttCreator.Office;

/// <summary>
/// A protection target: the worksheet a caller will write and the chart it belongs to.
/// </summary>
/// <param name="Worksheet">The worksheet the caller resolved, or <see langword="null"/> when it holds only a chart.</param>
/// <param name="Chart">The chart that worksheet belongs to, or <see langword="null"/> when no chart is known.</param>
/// <remarks>
/// <b>Why a value rather than another interface member.</b> Ownership is a fact about the CHART, and a
/// worksheet name is cosmetic, so a caller that has both must be able to say so. But a new guard member —
/// required OR default — is intercepted by a <c>Moq</c> proxy and answered with
/// <c>default(ProtectionGuardOutcome)</c>, which is <c>NoActiveWorkbook</c>: adding one refuses every command
/// in the contract suite that uses a mock guard (measured 2026-11-30, 55 facts). Carrying both values inside
/// the argument of the ONE member every fake already stubs adds the identity without adding a member.
/// </remarks>
public sealed record ProtectionTarget(object? Worksheet, GanttChartRef? Chart);

/// <summary>
/// A read-only port over the workbook-protection guard for destructive
/// commands. The guard is the first check in every mutating adapter per
/// ADR-0008 D4; it never mutates the workbook.
/// </summary>
/// <remarks>
/// <para>
/// The surface is deliberately primitive — no interop type crosses the port —
/// so the AddIn compilation never names
/// <c>Microsoft.Office.Interop.Excel</c> (the CS0433 duplicate-type hazard
/// documented on <see cref="IExcelApplicationAdapter"/>). Office-mutating
/// adapters depend on the port, not on the PIA.
/// </para>
/// <para>
/// The guard is read-only by contract: calling it must not change workbook
/// state. Every mutating adapter queries this port first and refuses on any
/// non-<c>NotProtected</c> outcome before it touches COM.
/// </para>
/// </remarks>
public interface IWorksheetProtectionGuard
{
    /// <summary>
    /// Queries the current workbook-protection state of the active worksheet and
    /// active workbook. This remains available for Ribbon/state probes; it is not
    /// sufficient authorization for a mutation against another worksheet.
    /// </summary>
    /// <returns>The typed active-sheet protection outcome.</returns>
    ProtectionGuardOutcome Query();

    /// <summary>
    /// Queries workbook structure protection and the contents protection of the
    /// supplied target worksheet. The target is supplied as an opaque object so
    /// Excel interop does not cross this port.
    /// </summary>
    /// <remarks>
    /// This is the authoritative check for a mutation against a worksheet other
    /// than the active one: <see cref="Query"/> reports the active sheet, whose
    /// protection says nothing about the target. It is deliberately abstract
    /// rather than defaulting to <see cref="Query"/>, because a default would
    /// silently substitute the active sheet for the target and authorise a
    /// mutation the caller meant to refuse.
    /// </remarks>
    /// <param name="target">The resolved target worksheet proxy.</param>
    /// <returns>The typed target protection outcome.</returns>
    ProtectionGuardOutcome QueryTarget(object? target);

    /// <summary>
    /// Reports the protection on one chart's worksheet, whatever sheet is active.
    /// </summary>
    /// <param name="chart">The chart the caller is about to write.</param>
    /// <returns>The typed target protection outcome.</returns>
    /// <remarks>
    /// <b>Why a default member.</b> A refresh pass is authorised by the sheet it will write, not by
    /// the sheet in front of the user: on a duplicated chart the two differ, and asking the active
    /// sheet either refuses the pass for someone else's protection or authorises it with another
    /// chart's ownership. Keying by chart needs the caller's chart, which
    /// <see cref="QueryTarget(object?)"/> cannot express without re-interpreting its argument. The
    /// default answers exactly as <see cref="Query()"/> does, so every existing implementation, fake
    /// and test keeps today's behaviour; <see cref="ExcelWorksheetProtectionGuard"/> overrides it
    /// with the chart's own sheet. A caller that also holds the worksheet should prefer
    /// <see cref="QueryTarget(object?)"/> with a <see cref="ProtectionTarget"/>, which carries both.
    /// </remarks>
    ProtectionGuardOutcome QueryForChart(GanttChartRef chart) => Query();
}
