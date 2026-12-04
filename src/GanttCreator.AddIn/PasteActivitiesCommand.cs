using System.Globalization;
using GanttCreator.Core;
using GanttCreator.Core.Paste;
using GanttCreator.Office;

namespace GanttCreator.AddIn;

/// <summary>
/// Pastes a two-to-four-column activity list into the visible Gantt table. The silent path
/// writes without a dialog when the parser is high-confidence; otherwise the preview dialog
/// owns the row-handling options. The command owns application-level translation and never
/// builds a scene, measures a panel or touches a shape.
/// </summary>
internal static class PasteActivitiesCommand
{
    /// <summary>Runs the production paste command in the current Excel session.</summary>
    /// <param name="forcePreview">Whether the split-button menu forced the preview.</param>
    /// <remarks>
    /// <b>The clipboard is read before anything touches the sheet.</b> Releasing the chart
    /// sheet's protection ends Excel's copy mode, and Excel then discards the delayed-render
    /// data it put on the clipboard, so a read taken after
    /// <see cref="RefreshSheetCommand.OpenProtectionWindow"/> finds zero formats and reports an
    /// empty clipboard even though the user copied a range (live 2026-12-03 10:39: the one
    /// attempt whose release was refused was the only one that reached the insert). The payload
    /// is captured here and replayed to <see cref="Run"/> through
    /// <see cref="PrefetchedClipboardPayload"/>, so the ordering is a property of the call rather
    /// than of the command body.
    /// </remarks>
    internal static void RunForExcel(bool forcePreview)
    {
        object? application = ExcelDna.Integration.ExcelDnaUtil.Application;
        ClipboardPayloadRead payload = new WindowsClipboardFormatReader().ReadPayload();

        if (!RefreshSheetCommand.TryResolveCommandChart(
                application, CommandErrorDialog.Show, out GanttChartRef? chart)
            || chart is null)
        {
            return;
        }

        // ADR-0055: the row insert and the render it schedules run inside the chart's release
        // window; the nested refresh releases once and protects once.
        using IDisposable window = RefreshSheetCommand.OpenProtectionWindow(chart);
        using ExcelApplicationStateScope scope = new(
            application, CommandBoundary.Instance.WriteTechnicalRecord);
        scope.SuppressScreenUpdating();
        scope.SuppressEvents();
        scope.SuppressAlerts();

        Run(
            new PrefetchedClipboardPayload(payload),
            new ExcelGanttRowInserter(
                application,
                outlineGroups: new ExcelOutlineGroupWriter(application),
                trace: CommandBoundary.Instance.WriteTechnicalRecord),
            new ExcelInsertedRowSelector(application),
            forcePreview,
            chart,
            CommandErrorDialog.Show,
            RibbonStateService.WriteStatusBar,
            RibbonStateService.Instance.ScheduleAutomaticRefresh,
            ShowPreview,
            ids => PasteUndoSession.Current.Arm(chart, ids),
            CommandBoundary.Instance.WriteTechnicalRecord);
    }

    /// <summary>Runs an injected paste command.</summary>
    /// <param name="clipboard">The clipboard payload port.</param>
    /// <param name="appender">The batch write port.</param>
    /// <param name="selector">Moves the selection onto the first pasted row.</param>
    /// <param name="forcePreview">Whether the preview is forced.</param>
    /// <param name="chart">The chart that receives the rows, or <see langword="null"/> for the first chart.</param>
    /// <param name="present">The user-safe refusal presenter.</param>
    /// <param name="status">The best-effort status line.</param>
    /// <param name="refresh">Schedules one refresh.</param>
    /// <param name="preview">Shows the preview and returns its result, or <see langword="null"/> when cancelled.</param>
    /// <param name="armUndo">Optional hook that arms the undo session with the ids that actually landed.</param>
    /// <param name="trace">Optional technical-record sink for the quick-path decision.</param>
    internal static void Run(
        IClipboardPayloadReader clipboard,
        IGanttRowBatchAppender appender,
        IInsertedRowSelector selector,
        bool forcePreview,
        GanttChartRef? chart,
        Action<string> present,
        Action<string> status,
        Action refresh,
        Func<PasteParseResult, string, Func<string, PasteParseOptions, PasteParseResult>, IReadOnlyList<GanttRowDto>?> preview,
        Action<IReadOnlyList<GanttRowId>>? armUndo = null,
        Action<string>? trace = null)
    {
        ArgumentNullException.ThrowIfNull(clipboard);
        ArgumentNullException.ThrowIfNull(appender);
        ArgumentNullException.ThrowIfNull(selector);
        ArgumentNullException.ThrowIfNull(present);
        ArgumentNullException.ThrowIfNull(status);
        ArgumentNullException.ThrowIfNull(refresh);
        ArgumentNullException.ThrowIfNull(preview);

        ClipboardPayloadRead payload = clipboard.ReadPayload();
        if (!payload.Succeeded)
        {
            CommandBoundary.SafePresent(present, TranslateClipboardFailure(payload.Failure));
            return;
        }

        string text = payload.Text ?? string.Empty;
        PasteParseResult result = ActivityPasteParser.Parse(text);
        if (result.Refusal == PasteRefusalKind.UnsupportedFormat
            && !string.IsNullOrWhiteSpace(payload.Html)
            && PasteHtmlTableConverter.TryConvert(payload.Html, out string htmlTable))
        {
            text = htmlTable;
            result = ActivityPasteParser.Parse(text);
        }

        if (result.Refusal is not null and not PasteRefusalKind.NoDataRows)
        {
            // A refusal never reached the technical record, so a live report such as "the column
            // count is incorrect" could not be matched to its kind or its sentence (live
            // 2026-12-04). The kind and the exact user-facing sentence are now recorded.
            string refusalMessage = TranslateRefusal(result);
            trace?.Invoke(string.Create(
                CultureInfo.InvariantCulture,
                $"gantt.paste refused kind={result.Refusal} message=\"{refusalMessage}\" rows={result.Rows.Count} reasons=\"{string.Join("|", result.PreviewReasons)}\""));
            CommandBoundary.SafePresent(present, refusalMessage);
            return;
        }

        bool needsPreview = forcePreview || !result.IsHighConfidence;
        trace?.Invoke(string.Create(
            CultureInfo.InvariantCulture,
            $"gantt.paste decision={(needsPreview ? "preview" : "silent")} forced={forcePreview} high={result.IsHighConfidence} profile={result.Profile} reasons=\"{string.Join("|", result.PreviewReasons)}\" rows={result.Rows.Count} write={result.Summary.RowsToWrite}"));

        IReadOnlyList<GanttRowDto> rows;
        if (needsPreview)
        {
            IReadOnlyList<GanttRowDto>? chosen = preview(
                result, text, ActivityPasteParser.Parse);
            if (chosen is null)
            {
                return;
            }

            rows = chosen;
        }
        else
        {
            rows =
            [
                .. result.IncludedRows
                    .Select(static row => row.Dto)
                    .OfType<GanttRowDto>(),
            ];
        }

        if (rows.Count == 0)
        {
            trace?.Invoke("gantt.paste refused kind=NoRows");
            CommandBoundary.SafePresent(present, NoRowsMessage);
            return;
        }

        GanttRowBatchOutcome outcome = appender.InsertMany(rows, chart);
        if (!outcome.Succeeded)
        {
            // Plan §8: a partial write records the ids that actually landed, so undo can
            // reverse the rows the user can see, and the landed rows are rendered.
            if (outcome.Refusal == GanttRowBatchRefusalReason.PartialWrite)
            {
                IReadOnlyList<GanttRowId> landed = ParseWrittenIds(outcome.WrittenIds);
                if (landed.Count > 0)
                {
                    armUndo?.Invoke(landed);
                }

                refresh();
            }

            CommandBoundary.SafePresent(present, TranslateOutcome(outcome));
            return;
        }

        SelectFirstPastedRow(selector, outcome, chart);
        armUndo?.Invoke(ParseWrittenIds(outcome.WrittenIds));
        status(string.Create(
            CultureInfo.InvariantCulture,
            $"Pasted {outcome.InsertedRowCount} row(s)."));
        refresh();
    }

    /// <summary>Parses the ids that landed into engine ids, skipping any unreadable token.</summary>
    /// <param name="writtenIds">The workbook id texts the batch reported.</param>
    /// <returns>The parsed ids, in paste order.</returns>
    internal static IReadOnlyList<GanttRowId> ParseWrittenIds(IReadOnlyList<string> writtenIds)
    {
        ArgumentNullException.ThrowIfNull(writtenIds);
        List<GanttRowId> ids = [];
        foreach (string text in writtenIds)
        {
            if (GanttRowId.TryParse(text, out GanttRowId? id) && id is not null)
            {
                ids.Add(id);
            }
        }

        return ids;
    }

    private static IReadOnlyList<GanttRowDto>? ShowPreview(
        PasteParseResult initial,
        string text,
        Func<string, PasteParseOptions, PasteParseResult> parse)
    {
        using PastePreviewForm form = new(initial, text, parse);
        return form.ShowDialog() == DialogResult.OK ? form.Result : null;
    }

    private static void SelectFirstPastedRow(
        IInsertedRowSelector selector,
        GanttRowBatchOutcome outcome,
        GanttChartRef? chart)
    {
        if (outcome.FirstBodyRow is not int first)
        {
            return;
        }

        // CA1031: a host selection failure must never turn a successful write into an error.
#pragma warning disable CA1031
        try
        {
            selector.SelectBodyRow(first, chart);
        }
        catch
        {
            // The rows exist; only the cursor stays put.
        }
#pragma warning restore CA1031
    }

    internal const string NoRowsMessage =
        "The clipboard list has no row that can be written. Add a description and a start or finish date, then paste again.";

    /// <summary>Translates a clipboard failure token to a user-safe sentence.</summary>
    /// <param name="failure">The token.</param>
    /// <returns>The sentence.</returns>
    internal static string TranslateClipboardFailure(string? failure) => failure switch
    {
        "clipboard-empty" =>
            "The clipboard is empty. Copy the activity list from Excel, a CSV file or a plain-text editor, then paste again.",
        "clipboard-no-text-formats" =>
            "The clipboard does not contain text. Copy the activity rows as cells or as plain text, then paste again.",
        null or "" =>
            "Gantt Creator could not read the clipboard. Copy the list again and retry.",
        _ when failure.StartsWith("clipboard-unavailable:", StringComparison.Ordinal) =>
            "Another window is holding the clipboard. Close the copy source (or wait a moment) and paste again.",
        _ when failure.StartsWith("clipboard-format-unavailable:", StringComparison.Ordinal) =>
            "The clipboard has data, but Gantt Creator could not read it. Copy the list again and paste.",
        _ => "Gantt Creator could not read the clipboard. Copy the list again and retry.",
    };

    /// <summary>Translates a Core parse refusal to a user-safe sentence.</summary>
    /// <param name="result">The parse result.</param>
    /// <returns>The sentence.</returns>
    internal static string TranslateRefusal(PasteParseResult result) => result.Refusal switch
    {
        // The parser's own sentence names the actual cause ("The header has no description
        // column.") and the generic one hides it behind a column count the user cannot act on
        // (live 2026-12-04: a Start/Finish clip reported "does not contain a two-to-four-column
        // activity list" when the real reason was the missing description column).
        PasteRefusalKind.UnsupportedFormat when !string.IsNullOrWhiteSpace(result.RefusalMessage) =>
            result.RefusalMessage,
        PasteRefusalKind.TooManyRows =>
            $"The list has more than {PasteLimits.MaxRows} rows. Paste it in smaller batches.",
        PasteRefusalKind.UnsupportedFormat =>
            "The clipboard does not contain a two-to-four-column activity list with a description and a date.",
        PasteRefusalKind.DescriptionTooLong =>
            $"A description is longer than {PasteLimits.MaxDescriptionLength} characters. Shorten it and paste again.",
        PasteRefusalKind.AmbiguousDates =>
            "A numeric date could mean day-first or month-first. Open Paste with preview... and choose the date order.",
        PasteRefusalKind.UnparseableDates =>
            "A date in the list cannot be read. Use a date such as 2024-01-31 or 31-Jan-2024.",
        PasteRefusalKind.BothDateSets =>
            "The list has both planned and actual date columns. Open Paste with preview... and choose one set.",
        PasteRefusalKind.UnrecognizedPreamble =>
            "The list starts with lines that are not a header. Open Paste with preview... to skip them.",
        PasteRefusalKind.ConflictingProfile =>
            "The list mixes P6 and generic signals. Open Paste with preview... and choose the profile.",
        PasteRefusalKind.DateOutOfRange =>
            "A date is outside the range Excel supports. Correct it and paste again.",
        PasteRefusalKind.NoDataRows or PasteRefusalKind.None =>
            result.RefusalMessage
                ?? "Gantt Creator could not read the clipboard list. Check the columns and try again.",
        _ => result.RefusalMessage
            ?? "Gantt Creator could not read the clipboard list. Check the columns and try again.",
    };

    /// <summary>Translates a batch outcome to a user-safe sentence.</summary>
    /// <param name="outcome">The outcome.</param>
    /// <returns>The sentence.</returns>
    internal static string TranslateOutcome(GanttRowBatchOutcome outcome) => outcome.Refusal switch
    {
        GanttRowBatchRefusalReason.NoRows =>
            "The clipboard list has no row that can be written.",
        GanttRowBatchRefusalReason.NoActiveWorkbook =>
            "Gantt Creator needs an open workbook. Open the workbook and paste again.",
        GanttRowBatchRefusalReason.TableMissing =>
            "Gantt Creator could not find tblGanttData. Run Initialise sheet before pasting.",
        GanttRowBatchRefusalReason.TargetProtected =>
            "The worksheet or workbook is protected, so nothing was pasted. Remove protection and try again.",
        GanttRowBatchRefusalReason.RowInsertRefused =>
            "Excel refused the row insert, so nothing was pasted. Try again; if it keeps failing, see the Diagnostics dialog.",
        GanttRowBatchRefusalReason.RowWriteRefused =>
            "Excel refused the cell write after the rows were inserted, so the pasted rows may be incomplete. Check the table and delete any incomplete rows.",
        GanttRowBatchRefusalReason.TypeOptionsUnavailable =>
            "Nothing was pasted because the Type dropdown could not be prepared. Repair the configuration and try again.",
        GanttRowBatchRefusalReason.PartialWrite =>
            "Only some rows were pasted. Check the table, delete any incomplete rows and paste the rest again.",
        _ => "Gantt Creator could not paste the list. Try again; if it keeps failing, see the Diagnostics dialog.",
    };
}

/// <summary>
/// A clipboard payload captured before the paste command touched the worksheet, replayed to
/// <see cref="PasteActivitiesCommand.Run"/> unchanged.
/// </summary>
/// <remarks>
/// The paste command must read the clipboard before it releases the chart sheet's protection:
/// releasing it ends Excel's copy mode and Excel discards the delayed-render data, so a read
/// taken inside the release window finds an empty clipboard (live 2026-12-03 10:39). Passing
/// the captured payload through this port makes that ordering explicit at the call site instead
/// of an ordering rule hidden inside <see cref="PasteActivitiesCommand.Run"/>.
/// </remarks>
/// <param name="payload">The payload already read from the clipboard.</param>
internal sealed class PrefetchedClipboardPayload(ClipboardPayloadRead payload) : IClipboardPayloadReader
{
    /// <inheritdoc />
    public ClipboardPayloadRead ReadPayload() => payload;
}
