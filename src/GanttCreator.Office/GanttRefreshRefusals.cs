using GanttCreator.Core;

namespace GanttCreator.Office;

/// <summary>Maps refresh refusals to their outcomes and trace lines.</summary>
internal sealed class GanttRefreshRefusals
{
    private readonly Action<string>? _trace;

    internal GanttRefreshRefusals(Action<string>? trace)
    {
        _trace = trace;
    }

    internal GanttRefreshOutcome Refuse(GanttRefreshRefusal refusal, string message)
    {
        // Every refusal travels through here, and until now none of them left a record: a refresh
        // that refused at step 1 and one that refused at step 3 were indistinguishable in the log,
        // while only the exception path wrote a CommandError. The reason is the one fact a live
        // diagnosis needs, so it is recorded once, here.
        _trace?.Invoke("gantt.refresh refusal=" + refusal + " message=" + OneLine(message));
        return GanttRefreshOutcome.Refused(refusal, message);
    }

    /// <summary>Renders a refusal message as one bounded diagnostic field.</summary>
    /// <param name="message">The user-facing explanation, or <see langword="null"/>.</param>
    /// <returns>One line of at most <see cref="_maxTraceMessageLength"/> characters.</returns>
    /// <remarks>
    /// A record is one log line, so a message carrying a newline would split it and a long one
    /// would bury the reason it is meant to explain. The refusal enum alone answered "which
    /// check" but never "why", which is what a live diagnosis needs next.
    /// </remarks>
    private static string OneLine(string? message)
    {
        if (string.IsNullOrWhiteSpace(message))
        {
            return "none";
        }

        string flattened = message.ReplaceLineEndings(" ").Trim();
        return flattened.Length <= _maxTraceMessageLength
            ? flattened
            : flattened[.._maxTraceMessageLength] + "...";
    }

    /// <summary>The longest refusal message one diagnostic record carries.</summary>
    private const int _maxTraceMessageLength = 160;

    /// <summary>
    /// Refuses with the worksheet writes that already landed before this point.
    /// </summary>
    /// <param name="refusal">Why the refresh did not complete.</param>
    /// <param name="message">The explanation shown to the user.</param>
    /// <param name="issues">The validation issues found.</param>
    /// <param name="durationCellsWritten">
    /// How many <c>Duration</c> cells were written before the refusal.
    /// </param>
    /// <param name="shapesWritten">How many shape operations ran before the refusal.</param>
    /// <param name="styleKeyCellsWritten">How many <c>StyleKey</c> cells were written before the refusal.</param>
    /// <returns>The refusal outcome, carrying the real counts.</returns>
    /// <remarks>
    /// <b>Why the counts cannot stay zero.</b> The class remark promises the caller can
    /// tell "the chart was not touched" from "the sheet was not touched at all". A
    /// plain <see cref="GanttRefreshOutcome.Refused"/> hardcodes both counts to zero,
    /// so a refusal that happened <em>after</em> the Duration write reported that
    /// nothing had been written when the Duration column had in fact been changed —
    /// untrue, and the kind of untruth a user hits as a workbook that is dirty for no
    /// stated reason. Every refusal reached after a mutation therefore reports what it
    /// actually did.
    /// </remarks>
    internal GanttRefreshOutcome RefuseAfterWrites(
        GanttRefreshRefusal refusal,
        string message,
        IReadOnlyList<GanttValidationIssue> issues,
        int durationCellsWritten,
        int shapesWritten = 0,
        int styleKeyCellsWritten = 0)
    {
        // The same record every other refusal writes. This is now the commonest
        // refusal shape — measurement, scene build, translation — and it used to write
        // NOTHING, so "Initialise leaves a blank sheet" had no line naming the cause:
        // the log showed the row-warning pass and then silence. A silent failure path
        // is indistinguishable from a pipeline that never ran.
        _trace?.Invoke("gantt.refresh refusal=" + refusal + " message=" + OneLine(message));
        return GanttRefreshOutcome.Refused(refusal, message, issues, durationCellsWritten, shapesWritten, styleKeyCellsWritten);
    }

    /// <summary>Turns a configuration read refusal into a message that names the remedy.</summary>
    /// <param name="refusal">The reason the catalogue reader refused.</param>
    /// <returns>A user-facing sentence with the action to take.</returns>
    /// <remarks>
    /// The commonest refusal is a workbook written by an earlier schema: the catalogue hash moved,
    /// the read refuses, and the only way forward is Initialise (ADR-0029 D6 — no migration). The
    /// generic "could not be read" message named no action, which is how a schema bump presented as a
    /// completely dead add-in.
    /// </remarks>
    internal static string Describe(ConfigReadRefusalReason refusal) => refusal switch
    {
        ConfigReadRefusalReason.NoActiveWorkbook =>
            "There is no active workbook to refresh.",
        // Every remedy below is Fix, because the ribbon carries no Initialise command: a
        // message that names a command the user cannot reach is the same as no message.
        // Fix rewrites the catalogue tables from the code-owned definitions and stamps the
        // version and hash, which is exactly what an older workbook needs.
        ConfigReadRefusalReason.ConfigSheetMissing =>
            "This workbook has no Gantt Creator configuration sheet. Run Fix to rebuild it, then refresh again.",
        ConfigReadRefusalReason.TableMissing =>
            "The configuration sheet is missing a catalogue table. Run Fix to restore it, then refresh again.",
        ConfigReadRefusalReason.HeaderMismatch =>
            "The configuration sheet's tables have been edited. " +
            "Run Fix to restore them, then refresh again.",
        ConfigReadRefusalReason.RowCountMismatch =>
            "This workbook's Gantt Creator configuration has the wrong number of catalogue rows - " +
            "usually because the workbook was saved by an earlier version. " +
            "Run Fix to update it, then refresh again.",
        ConfigReadRefusalReason.CatalogueMismatch =>
            "This workbook's Gantt Creator configuration does not match this version. " +
            "Run Fix to update it, then refresh again.",
        ConfigReadRefusalReason.CatalogueHashMismatch =>
            "This workbook's Gantt Creator configuration was written by an earlier version. " +
            "Run Fix to update it, then refresh again.",
        ConfigReadRefusalReason.ValueOutOfRange =>
            "A value in the configuration sheet is not valid. Run Fix to restore it, then refresh again.",
        ConfigReadRefusalReason.BadColourFormat =>
            "A colour in the configuration sheet is not in the required format. " +
            "Run Fix to restore it, then refresh again.",
        _ => "The Gantt Creator configuration could not be read from the hidden configuration sheet.",
    };

    internal static string Describe(GanttTableReadRefusalReason refusal) =>
        refusal switch
        {
            GanttTableReadRefusalReason.NoActiveWorkbook =>
                "There is no active workbook to refresh.",
            GanttTableReadRefusalReason.TableMissing =>
                "The Gantt table was not found on the active sheet.",
            GanttTableReadRefusalReason.TableUnreadable =>
                "The Gantt table was found but its columns do not match the Gantt Creator schema. Run Fix to repair it.",
            GanttTableReadRefusalReason.DateSystemUnsupported =>
                "This workbook uses the 1904 date system, which Gantt Creator does not support.",
            _ => "The Gantt table could not be read.",
        };
}
