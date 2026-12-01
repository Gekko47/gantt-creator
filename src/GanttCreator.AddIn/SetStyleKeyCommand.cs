using GanttCreator.Core;
using GanttCreator.Office;

namespace GanttCreator.AddIn;

/// <summary>
/// Sets the selected row's <c>StyleKey</c> cell (R5.6a: table write, never
/// shape edit; bespoke per entity — ruling 1 — so the command re-reads the
/// selection at execution and refuses anything that is not exactly one body
/// row). The command owns outcome-to-message translation; selection
/// resolution and the cell write belong to the Office ports.
/// </summary>
internal static class SetStyleKeyCommand
{
    /// <summary>Runs the production style-key command in the current Excel session.</summary>
    /// <param name="styleKey">The exact style key to assign to the selected row.</param>
    internal static void RunForExcel(string styleKey)
    {
        object? application = ExcelDna.Integration.ExcelDnaUtil.Application;
        if (!RefreshSheetCommand.TryResolveCommandChart(
                application, CommandErrorDialog.Show, out GanttChartRef? resolvedChart)
            || resolvedChart is null)
        {
            return;
        }

        Run(
            new ExcelStyleKeyMutator(application),
            new ExcelSelectionIdentifier(application),
            CommandErrorDialog.Show,
            styleKey,
            resolvedChart);
    }

    /// <summary>Runs an injected style-key command.</summary>
    /// <param name="mutator">The style-key mutation port.</param>
    /// <param name="selection">The standalone selection identifier (ruling 1).</param>
    /// <param name="presenter">The user-safe refusal presenter.</param>
    /// <param name="styleKey">The exact style key to assign to the selected row.</param>
    /// <param name="chart">
    /// The active chart the write targets. Required: an unresolved chart refuses before this call
    /// (ADR-0078 D4), so the write can never fall back to the first-match table.
    /// </param>
    internal static void Run(
        IStyleKeyMutator mutator,
        ISelectionIdentifier selection,
        Action<string> presenter,
        string styleKey,
        GanttChartRef chart)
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
                StyleKeyRefusalTranslator.TranslateNotSingleRow))
        {
            return;
        }

        StyleKeyMutationOutcome outcome = mutator.SetStyleKey(chart, styleKey);

        // R2.2/R2.6: success is silent; the post-command ribbon refresh
        // handles any enabled-state consequences (R1.5 D3).
        if (outcome.Succeeded)
        {
            return;
        }

        CommandBoundary.SafePresent(presenter, StyleKeyRefusalTranslator.Translate(outcome));
    }

}
