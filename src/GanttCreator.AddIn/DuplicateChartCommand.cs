using GanttCreator.Core;
using GanttCreator.Office;

namespace GanttCreator.AddIn;

/// <summary>
/// Duplicates the active chart sheet as a new chart (ADR-0078 D3, D5).
/// </summary>
/// <remarks>
/// <para>
/// <b>The sequence.</b> Resolve the active chart, ask the duplicator to copy it into a new
/// <c>tblGanttData_N</c> table with a fresh sheet-scoped <c>ChartId</c>, then schedule ONE refresh for
/// the new chart. The refresh renders the copy and its arming pass leaves the copy protected; the
/// command itself applies no protection, because the R11.3a probe measured that a protected sheet
/// copies and the copy arrives unprotected.
/// </para>
/// <para>
/// <b>Refusals are presented, not thrown.</b> No active chart and a duplicator refusal both reach the
/// injected presenter and leave the workbook as it was; the duplicator owns the rollback of a copy
/// that failed after it was made.
/// </para>
/// </remarks>
internal static class DuplicateChartCommand
{
    /// <summary>The "no overrides yet" map: the scoped write that creates the empty table.</summary>
    private static readonly IReadOnlyDictionary<string, string?> _noOverrides =
        new Dictionary<string, string?>(StringComparer.Ordinal);

    /// <summary>Runs the production duplicate in the current Excel session.</summary>
    internal static void RunForExcel()
    {
        object? application = ExcelDna.Integration.ExcelDnaUtil.Application;

        _ = Run(
            new ExcelChartSheetDuplicator(application),
            new ExcelGanttChartLocator(application),
            CommandErrorDialog.Show,
            scheduleRefresh: null,
            catalogueWriter: new ExcelConfigCatalogueWriter(application),
            // The source may be protected from before this session, so the window releases what it
            // cannot prove it owns; the arming path re-applies it when the copy is rendered.
            openReleaseWindow: chart =>
                RefreshSheetCommand.OpenProtectionWindow(chart, releaseForeignProtection: true),
            announce: RibbonStateService.WriteStatusBar);

        RibbonStateService.Instance.RefreshAfterTableChange();
    }

    /// <summary>Runs an injected duplicate, for tests and for the R4.9 wiring.</summary>
    /// <param name="duplicator">Performs the copy and the identity write.</param>
    /// <param name="locator">Names the chart to duplicate.</param>
    /// <param name="presenter">The user-safe refusal presenter.</param>
    /// <param name="scheduleRefresh">
    /// Schedules the render for the new chart, or <see langword="null"/> to use the production
    /// scheduler path. Tests pass their own to observe the chart without an Excel host.
    /// </param>
    /// <param name="catalogueWriter">
    /// Prepares the copy's <c>tblGanttChartSettings</c> with an empty scoped write (plan §5 rule
    /// 5), or <see langword="null"/> to leave the table to the first override write. A refused
    /// preparation is reported and does not undo the copy: the chart is valid and reads the
    /// workbook defaults until its first change.
    /// </param>
    /// <param name="openReleaseWindow">
    /// Opens the ADR-0055 release window for the source chart before the copy is attempted (plan §5
    /// rule 2), or <see langword="null"/> when the caller owns that decision. The window is
    /// disposed before this method returns, so a refused copy cannot leave the source released.
    /// </param>
    /// <param name="announce">
    /// Receives the approved success sentence for the status bar (owner default 2026-11-28), or
    /// <see langword="null"/> in tests that do not present it. A refusal presents through
    /// <paramref name="presenter"/> and never calls this.
    /// </param>
    /// <returns>The duplicate's outcome, so a caller can record it.</returns>
    internal static ChartDuplicateOutcome Run(
        IChartSheetDuplicator duplicator,
        IGanttChartLocator locator,
        Action<string> presenter,
        Action<GanttChartRef>? scheduleRefresh = null,
        IConfigCatalogueWriter? catalogueWriter = null,
        Func<GanttChartRef?, IDisposable>? openReleaseWindow = null,
        Action<string>? announce = null)
    {
        ArgumentNullException.ThrowIfNull(duplicator);
        ArgumentNullException.ThrowIfNull(locator);
        ArgumentNullException.ThrowIfNull(presenter);

        GanttChartRef? active = locator.FindActiveChart();
        if (active is null)
        {
            presenter("Duplicate needs an active Gantt chart. Select the chart sheet and try again.");
            return ChartDuplicateOutcome.Refused(ChartDuplicateRefusal.NoActiveChart);
        }

        // ADR-0055: a protected source refuses to be copied, and the chart lock leaves it
        // protected, so the duplicate runs inside the same release window an automatic pass uses.
        using IDisposable? window = openReleaseWindow?.Invoke(active);

        ChartDuplicateOutcome outcome = duplicator.Duplicate(active);
        if (!outcome.Succeeded)
        {
            presenter(Describe(outcome.Refusal!.Value));
            return outcome;
        }

        if (catalogueWriter is not null && outcome.Chart is { } copy && !copy.Id.IsDefault)
        {
            // ADR-0078 §5 rule 5: the FIRST write to _GanttCreatorConfig is the copy's empty
            // settings table, so the scoped read/write path exists before the user edits it.
            // The copy is already valid, so a refusal here is a warning, not a rollback.
            ConfigWriteOutcome prepared = catalogueWriter.WriteChartSettings(copy.Id, _noOverrides);
            if (!prepared.Succeeded)
            {
                presenter(
                    "The copied chart was created, but its settings table could not be prepared "
                    + $"({prepared.Refusal}). Its settings follow the workbook defaults until the "
                    + "first change.");
            }
        }

        if (outcome.Chart is { } created)
        {
            announce?.Invoke(
                $"Copied the chart to '{created.SheetName}'. The copy keeps the rows and has its own settings.");
        }

        // A successful duplicate always names its copy, and the render it schedules must name it
        // too: the automatic path has no null arm left to fall back through (plan §16.9 C5c).
        if (outcome.Chart is { } createdChart)
        {
            (scheduleRefresh ?? RefreshSheetCommand.RunSilentForChart)(createdChart);
        }

        return outcome;
    }

    /// <summary>Describes a refusal for the user.</summary>
    /// <param name="refusal">The refusal reason.</param>
    /// <returns>A one-sentence, user-safe message.</returns>
    private static string Describe(ChartDuplicateRefusal refusal) => refusal switch
    {
        ChartDuplicateRefusal.NoActiveChart =>
            "Duplicate needs an active Gantt chart. Select the chart sheet and try again.",
        ChartDuplicateRefusal.NoActiveWorkbook =>
            "Duplicate could not run: no workbook is open in Excel.",
        ChartDuplicateRefusal.SourceMissing =>
            "Duplicate could not run: the active chart's table is no longer on its sheet.",
        ChartDuplicateRefusal.CopyFailed =>
            "Duplicate could not run: Excel refused to copy the chart sheet.",
        ChartDuplicateRefusal.TableRenameFailed =>
            "Duplicate could not run: the copy's data table could not be named. The copy was removed.",
        ChartDuplicateRefusal.IdentityWriteFailed =>
            "Duplicate could not run: the copy's chart identity could not be written. The copy was removed.",
        ChartDuplicateRefusal.TargetProtected =>
            "Duplicate could not run: the sheet is protected. Unlock the chart and try again.",
        _ => "Duplicate could not run.",
    };
}
