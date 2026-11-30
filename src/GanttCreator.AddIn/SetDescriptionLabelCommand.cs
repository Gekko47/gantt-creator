using GanttCreator.Core;
using GanttCreator.Office;

namespace GanttCreator.AddIn;

/// <summary>
/// Sets the selected row's <c>LabelPosition</c> cell (R5.5 D2: table write,
/// never shape edit; bespoke per entity — ruling 1 — so the command re-reads
/// the selection at execution and refuses anything that is not exactly one
/// body row). The command owns outcome-to-message translation; selection
/// resolution and the cell write belong to the Office ports.
/// </summary>
internal static class SetDescriptionLabelCommand
{
    /// <summary>Runs the production description-label command in the current Excel session.</summary>
    /// <param name="position">The position to write, or null to clear the cell (Default).</param>
    internal static void RunForExcel(GanttLabelPosition? position)
    {
        object? application = ExcelDna.Integration.ExcelDnaUtil.Application;
        if (!RefreshSheetCommand.TryResolveCommandChart(
                application, CommandErrorDialog.Show, out GanttChartRef? chart))
        {
            return;
        }

        Run(
            new ExcelLabelPositionMutator(application),
            new ExcelSelectionIdentifier(application),
            CommandErrorDialog.Show,
            position,
            chart);
    }

    /// <summary>Runs an injected description-label command.</summary>
    /// <param name="mutator">The description-label mutation port.</param>
    /// <param name="selection">The standalone selection identifier (ruling 6).</param>
    /// <param name="presenter">The user-safe refusal presenter.</param>
    /// <param name="position">The position to write, or null to clear the cell (Default).</param>
    /// <param name="chart">
    /// The active chart the write targets, or <see langword="null"/> for the first-match table.
    /// </param>
    internal static void Run(
        ILabelPositionMutator mutator,
        ISelectionIdentifier selection,
        Action<string> presenter,
        GanttLabelPosition? position,
        GanttChartRef? chart = null)
    {
        ArgumentNullException.ThrowIfNull(mutator);
        ArgumentNullException.ThrowIfNull(selection);
        ArgumentNullException.ThrowIfNull(presenter);

        // Ruling 1 at execution time: the ribbon gate may have been stale, so the
        // selection is re-read and a non-single-row selection refuses before the
        // mutator runs; the translator keeps this command's own wording.
        if (!CommandPreconditions.TryRequireSingleBodyRow(
                selection,
                presenter,
                DescriptionLabelRefusalTranslator.TranslateNotSingleRow))
        {
            return;
        }

        LabelPositionMutationOutcome outcome = mutator.SetLabelPosition(position, chart);

        // R2.2/R2.6: success is silent; the post-command ribbon refresh
        // handles any enabled-state consequences (R1.5 D3).
        if (outcome.Succeeded)
        {
            return;
        }

        CommandBoundary.SafePresent(presenter, DescriptionLabelRefusalTranslator.Translate(outcome));
    }

}
