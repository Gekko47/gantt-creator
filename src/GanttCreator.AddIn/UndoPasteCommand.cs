using System.Globalization;
using GanttCreator.Core;
using GanttCreator.Office;

namespace GanttCreator.AddIn;

/// <summary>
/// Undoes the last paste by identity: the recorded ids must still form one contiguous,
/// child-free block before one batch delete runs. A refusal changes nothing and keeps the
/// session armed so the user can retry.
/// </summary>
internal static class UndoPasteCommand
{
    /// <summary>Runs the production undo command in the current Excel session.</summary>
    internal static void RunForExcel()
    {
        object? application = ExcelDna.Integration.ExcelDnaUtil.Application;
        if (!RefreshSheetCommand.TryResolveCommandChart(
                application, CommandErrorDialog.Show, out GanttChartRef? chart)
            || chart is null)
        {
            return;
        }

        using IDisposable window = RefreshSheetCommand.OpenProtectionWindow(chart);
        using ExcelApplicationStateScope scope = new(
            application, CommandBoundary.Instance.WriteTechnicalRecord);
        scope.SuppressScreenUpdating();
        scope.SuppressEvents();
        scope.SuppressAlerts();

        Run(
            PasteUndoSession.Current,
            new ExcelRowBatchDeleter(
                application,
                outlineGroups: new ExcelOutlineGroupWriter(application),
                trace: CommandBoundary.Instance.WriteTechnicalRecord),
            new ExcelInsertedRowSelector(application),
            chart,
            CommandErrorDialog.Show,
            RibbonStateService.WriteStatusBar,
            RibbonStateService.Instance.ScheduleAutomaticRefresh,
            () => RibbonStateService.Instance.Refresh());
    }

    /// <summary>Runs an injected undo command.</summary>
    /// <param name="session">The armed session.</param>
    /// <param name="deleter">The batch delete port.</param>
    /// <param name="selector">Moves the selection beside the deleted block, or <see langword="null"/> to leave it.</param>
    /// <param name="chart">The chart the user is looking at.</param>
    /// <param name="present">The user-safe refusal presenter.</param>
    /// <param name="status">The best-effort status line.</param>
    /// <param name="refresh">Schedules one refresh.</param>
    /// <param name="ribbonChanged">Republishes the ribbon after success.</param>
    internal static void Run(
        PasteUndoSession session,
        IRowBatchDeleter deleter,
        IInsertedRowSelector? selector,
        GanttChartRef? chart,
        Action<string> present,
        Action<string> status,
        Action refresh,
        Action? ribbonChanged = null)
    {
        ArgumentNullException.ThrowIfNull(session);
        ArgumentNullException.ThrowIfNull(deleter);
        ArgumentNullException.ThrowIfNull(present);
        ArgumentNullException.ThrowIfNull(status);
        ArgumentNullException.ThrowIfNull(refresh);

        if (!session.TryGet(chart, out IReadOnlyList<GanttRowId> ids))
        {
            CommandBoundary.SafePresent(present, UndoUnavailableMessage);
            return;
        }

        RowBatchDeleteOutcome outcome = deleter.RemoveRows(ids, chart);
        if (!outcome.Succeeded)
        {
            CommandBoundary.SafePresent(present, Translate(outcome));
            return;
        }

        session.Clear();
        SelectBesideDeletedBlock(selector, outcome, chart);
        status(string.Create(
            CultureInfo.InvariantCulture,
            $"Undid the paste of {outcome.DeletedRowCount} row(s)."));
        refresh();
        ribbonChanged?.Invoke();
    }

    private static void SelectBesideDeletedBlock(
        IInsertedRowSelector? selector,
        RowBatchDeleteOutcome outcome,
        GanttChartRef? chart)
    {
        if (selector is null || outcome.FirstDeletedRow is not int first)
        {
            return;
        }

        // The removed block is gone, so the row above it is the nearest survivor. When
        // the block started at body row 1 the next row has moved up into that slot.
        int target = first > 1 ? first - 1 : 1;

        // CA1031: the rows are already deleted; a host selection failure must not turn
        // that into an error.
#pragma warning disable CA1031
        try
        {
            selector.SelectBodyRow(target, chart);
        }
        catch
        {
            // The rows are gone; only the cursor stays put.
        }
#pragma warning restore CA1031
    }

    /// <summary>The sentence shown when the session is empty or the chart changed.</summary>
    internal const string UndoUnavailableMessage =
        "There is no recent paste to undo on this chart, or the pasted rows have moved. Nothing was deleted.";

    /// <summary>Translates a batch-delete refusal to a user-safe sentence.</summary>
    /// <param name="outcome">The outcome.</param>
    /// <returns>The sentence.</returns>
    internal static string Translate(RowBatchDeleteOutcome outcome) => outcome.Refusal switch
    {
        RowBatchDeleteRefusalReason.NoActiveWorkbook =>
            "Gantt Creator needs an open workbook. Open the workbook and try the undo again.",
        RowBatchDeleteRefusalReason.TableMissing =>
            "Gantt Creator could not find tblGanttData, so nothing was deleted.",
        RowBatchDeleteRefusalReason.TargetProtected =>
            "The worksheet or workbook is protected, so nothing was deleted. Remove protection and undo again.",
        RowBatchDeleteRefusalReason.RowsMoved =>
            "The pasted rows have moved, changed or been removed since the paste, so Gantt Creator cannot prove it would delete the right block. Nothing was deleted.",
        RowBatchDeleteRefusalReason.HasChildren =>
            "A pasted row now has children, so deleting the block would orphan them. Nothing was deleted; remove the children first.",
        _ => "Gantt Creator could not undo the paste. Nothing was deleted; try again or see the Diagnostics dialog.",
    };
}
