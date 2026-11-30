// Namespace alias rather than a wholesale using: Microsoft.Office.Interop.Excel
// declares its own Action type, which would collide with System.Action under a
// plain `using Microsoft.Office.Interop.Excel;`.
using GanttCreator.Core;
using Excel = Microsoft.Office.Interop.Excel;

namespace GanttCreator.Office;

/// <summary>
/// Live <see cref="IWorksheetProtectionGuard"/> over the Excel application
/// object. Queries the active worksheet's <c>ProtectContents</c> and the
/// active workbook's <c>ProtectStructure</c> and returns a typed outcome;
/// read-only by contract — never mutates the workbook.
/// </summary>
/// <param name="application">
/// The Excel application object (for example
/// <c>ExcelDnaUtil.Application</c>), or <see langword="null"/> when the host
/// supplied none. A foreign object fails the interface cast and degrades to the
/// <c>NoActiveWorkbook</c> outcome.
/// </param>
/// <param name="ownershipSource">
/// Supplies whether the protection on the Gantt worksheet is the add-in's own (ADR-0055), or
/// <see langword="null"/> when no ownership is configured — in which case a protected sheet
/// refuses exactly as it always has.
/// </param>
/// <remarks>
/// <para>
/// COM ownership: the <c>Application</c>, <c>Workbook</c>, and
/// <c>Worksheet</c> proxies reached here are Excel-owned shared roots. This
/// adapter takes no ownership of them, never calls
/// <c>FinalReleaseComObject</c>, and force-releases nothing (the ownership
/// policy of <see cref="ExcelApplicationAdapter"/>). Every proxy is held in a
/// local and used without chained member expressions; the worksheet is reached
/// through <see cref="GetActiveSheet(Excel.Workbook)"/> rather than a chained
/// <c>application.ActiveWorkbook.ActiveSheet</c> expression.
/// </para>
/// <para>
/// Probe properties (R2.7a evidence ledger): <c>Worksheet.ProtectContents</c>
/// (<c>System.Boolean</c>, read-only) and <c>Workbook.ProtectStructure</c>
/// (<c>System.Boolean</c>, read-only) were verified against the installed
/// <c>Microsoft.Office.Interop.Excel</c> 16.0.0 PIA and the Microsoft Learn
/// definition before this guard was written. Both are read-only; the guard
/// never writes protection state.
/// </para>
/// <para>
/// The <c>internal virtual</c> accessors isolate the COM parameterised
/// properties (<c>Workbook.ActiveSheet</c>, <c>Sheets.Item</c>) and the
/// <c>Worksheet</c>/<c>Workbook</c> interface casts so contract tests can
/// substitute them without a live Excel host (CS0855); the real behaviour is
/// exercised by the tagged live-Office integration test.
/// </para>
/// </remarks>
public class ExcelWorksheetProtectionGuard(
    object? application,
    IProtectionOwnershipSource? ownershipSource = null) : IWorksheetProtectionGuard
{
    private readonly Excel.Application? _application = application as Excel.Application;

    /// <summary>
    /// The ownership fact.
    /// </summary>
    /// <remarks>
    /// <para>
    /// Read as a field, never fetched: ADR-0055 requires the ownership decision to add no host
    /// call to the refresh, so the answer is handed in once and read here as many times as the
    /// guard is asked.
    /// </para>
    /// <para>
    /// A caller that supplies nothing gets <see cref="ProtectionOwnershipSource.Shared"/>, because
    /// every adapter in this assembly constructs its own guard and the fact is a property of the
    /// session, not of the adapter. That source starts <see langword="false"/>, so a guard built
    /// outside the add-in — a test, a tool — behaves exactly as it did before ADR-0055.
    /// </para>
    /// </remarks>
    private readonly IProtectionOwnershipSource _ownershipSource =
        ownershipSource ?? ProtectionOwnershipSource.Shared;

    /// <inheritdoc />
    public ProtectionGuardOutcome Query()
    {
        Excel.Application? application = _application;
        if (application is null)
        {
            return ProtectionGuardOutcome.NoActiveWorkbook;
        }

        Excel.Workbook? workbook = application.ActiveWorkbook;
        if (workbook is null)
        {
            return ProtectionGuardOutcome.NoActiveWorkbook;
        }

        if (IsWorkbookStructureProtected(workbook))
        {
            return ProtectionGuardOutcome.WorkbookStructureProtected;
        }

        Excel._Worksheet? sheet = GetActiveSheet(workbook);
        return sheet is null
            ? ProtectionGuardOutcome.NoActiveWorkbook
            : ProtectedOutcome(sheet);
    }

    /// <inheritdoc />
    public ProtectionGuardOutcome QueryTarget(object? target)
    {
        Excel.Application? application = _application;
        if (application is null)
        {
            return ProtectionGuardOutcome.NoActiveWorkbook;
        }

        Excel.Workbook? workbook = application.ActiveWorkbook;
        return workbook is null
            ? ProtectionGuardOutcome.NoActiveWorkbook
            : IsWorkbookStructureProtected(workbook)
                ? ProtectionGuardOutcome.WorkbookStructureProtected
                : ResolveTarget(target);
    }

    /// <summary>Answers one target shape, authorising a scoped target by its chart first.</summary>
    /// <param name="target">A <see cref="ProtectionTarget"/>, a worksheet, or something else.</param>
    /// <returns>The typed target protection outcome.</returns>
    /// <remarks>
    /// A <see cref="ProtectionTarget"/> that names a chart the add-in owns is authorised without reading the
    /// sheet at all, so a rename cannot make the add-in refuse its own protection. Anything else falls back to
    /// the worksheet's own protection, which is the pre-existing answer.
    /// </remarks>
    private ProtectionGuardOutcome ResolveTarget(object? target) => target switch
    {
        ProtectionTarget { Chart: { } chart } when _ownershipSource.IsOwnedFor(chart) =>
            ProtectionGuardOutcome.NotProtected,
        ProtectionTarget { Worksheet: Excel._Worksheet scoped } => ProtectedOutcome(scoped),
        ProtectionTarget => ProtectionGuardOutcome.NoActiveWorkbook,
        Excel._Worksheet sheet => ProtectedOutcome(sheet),
        _ => ProtectionGuardOutcome.NoActiveWorkbook,
    };

    /// <inheritdoc />
    /// <remarks>
    /// The chart names its own sheet, so this is the pass's target rather than the active one. A
    /// refresh on a duplicated chart is then authorised, or refused, by ITS protection state — the
    /// previous active-sheet answer could refuse a pass for the user's own protection on another
    /// chart, or authorise it using that chart's ownership (plan §13.5).
    /// </remarks>
    public ProtectionGuardOutcome QueryForChart(GanttChartRef chart)
    {
        ArgumentNullException.ThrowIfNull(chart);

        Excel.Application? application = _application;
        if (application is null)
        {
            return ProtectionGuardOutcome.NoActiveWorkbook;
        }

        Excel.Workbook? workbook = application.ActiveWorkbook;
        return workbook is null
            ? ProtectionGuardOutcome.NoActiveWorkbook
            : IsWorkbookStructureProtected(workbook)
                ? ProtectionGuardOutcome.WorkbookStructureProtected
                : _ownershipSource.IsOwnedFor(chart)
                    // Ownership is a fact about the CHART, so it needs no sheet lookup: a sheet we own is
                    // authorised even when the user renamed it after the chart was captured.
                    ? ProtectionGuardOutcome.NotProtected
                    : GetSheetByName(workbook, chart.SheetName) is { } sheet
                        ? ProtectedOutcome(sheet)
                        : ProtectionGuardOutcome.NoActiveWorkbook;
    }


    /// <summary>Reads one worksheet by name. Test seam over the <c>Sheets</c> indexer.</summary>
    /// <param name="workbook">The active workbook.</param>
    /// <param name="sheetName">The worksheet name the chart carries.</param>
    /// <returns>The worksheet, or <see langword="null"/> when the name does not resolve.</returns>
    internal virtual Excel._Worksheet? GetSheetByName(Excel.Workbook workbook, string sheetName)
    {
        ArgumentNullException.ThrowIfNull(workbook);

        if (string.IsNullOrWhiteSpace(sheetName))
        {
            return null;
        }

        Excel.Sheets? sheets = workbook.Sheets;
        if (sheets is null)
        {
            return null;
        }

        try
        {
            return sheets[sheetName] as Excel._Worksheet;
        }
        catch (System.Runtime.InteropServices.COMException)
        {
            return null;
        }
    }

    /// <summary>
    /// Maps a worksheet's protection state to the guard's answer, honouring add-in ownership.
    /// </summary>
    /// <param name="worksheet">The worksheet the caller intends to write.</param>
    /// <returns>
    /// <see cref="ProtectionGuardOutcome.NotProtected"/> when the sheet is open or the add-in owns
    /// the protection, otherwise <see cref="ProtectionGuardOutcome.SheetProtected"/>.
    /// </returns>
    /// <remarks>
    /// <para>
    /// <b>Ownership (ADR-0055).</b> The add-in protects a Gantt chart worksheet so its shapes can be
    /// locked, which would otherwise make the sheet unwritable to the very code that protects it.
    /// When ownership is recorded for that chart, a protected sheet is authorised; when it is not,
    /// the sheet refuses exactly as before.
    /// </para>
    /// <para>
    /// <b>The flag is keyed by sheet (ADR-0078 D7).</b> It has to be: the add-in now protects one
    /// worksheet per chart, so a single session-wide flag let a pass on one chart authorise a write
    /// to another chart's protected sheet — including protection the user applied. The question is
    /// asked with the sheet's own name, which is the one identity this guard can read without a
    /// second workbook walk, and the source answers for the chart that names it.
    /// </para>
    /// </remarks>
    private ProtectionGuardOutcome ProtectedOutcome(Excel._Worksheet worksheet) =>
        !IsWorksheetProtected(worksheet) || _ownershipSource.IsOwnedFor(worksheet.Name)
            ? ProtectionGuardOutcome.NotProtected
            : ProtectionGuardOutcome.SheetProtected;

    /// <summary>
    /// Returns the active sheet of the workbook. Test seam over the COM
    /// parameterised <c>Workbook.ActiveSheet</c> property (CS0855).
    /// </summary>
    /// <param name="workbook">The workbook.</param>
    /// <returns>
    /// The active <c>Worksheet</c>, or <see langword="null"/> when the workbook
    /// has no active sheet.
    /// </returns>
    internal virtual Excel._Worksheet? GetActiveSheet(Excel.Workbook workbook) =>
        workbook.ActiveSheet as Excel._Worksheet;

    /// <summary>
    /// Returns <c>true</c> when the worksheet's contents are protected. Test
    /// seam over the <c>ProtectContents</c> read-only property.
    /// </summary>
    /// <param name="worksheet">The worksheet.</param>
    /// <returns>
    /// <c>true</c> when <c>ProtectContents</c> is <c>true</c>.
    /// </returns>
    internal virtual bool IsWorksheetProtected(Excel._Worksheet worksheet) =>
        worksheet.ProtectContents;

    /// <summary>
    /// Returns <c>true</c> when the workbook structure is protected. Test seam
    /// over the <c>ProtectStructure</c> read-only property.
    /// </summary>
    /// <param name="workbook">The workbook.</param>
    /// <returns>
    /// <c>true</c> when <c>ProtectStructure</c> is <c>true</c>.
    /// </returns>
    internal virtual bool IsWorkbookStructureProtected(Excel.Workbook workbook) =>
        workbook.ProtectStructure;
}
