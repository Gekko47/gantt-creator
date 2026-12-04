using GanttCreator.Core;
using GanttCreator.Core.Paste;
using GanttCreator.Office;

namespace GanttCreator.AddIn.Tests;

public sealed class PasteActivitiesCommandTests
{
    [Fact]
    public void High_confidence_text_writes_without_the_preview()
    {
        FakeClipboard clipboard = new(
            ClipboardPayloadRead.ForSuccess("Design\t2024-01-01\t2024-01-05", null));
        FakeAppender appender = new();
        FakeSelector selector = new();
        List<string> presented = [];
        List<string> statuses = [];
        int refreshes = 0;
        int previews = 0;

        PasteActivitiesCommand.Run(
            clipboard,
            appender,
            selector,
            forcePreview: false,
            chart: null,
            presented.Add,
            statuses.Add,
            () => refreshes++,
            (_, _, _) =>
            {
                previews++;
                return null;
            });

        Assert.Equal(0, previews);
        _ = Assert.Single(appender.Rows);
        Assert.Equal("Design", appender.Rows[0].Description);
        _ = Assert.Single(statuses);
        Assert.Equal(1, refreshes);
        Assert.Equal(1, selector.LastBodyIndex);
        Assert.Empty(presented);
    }

    [Fact]
    public void A_successful_paste_arms_undo_with_the_ids_that_landed()
    {
        GanttRowId landed = GanttRowId.New();
        FakeClipboard clipboard = new(
            ClipboardPayloadRead.ForSuccess("Design\t2024-01-01\t2024-01-05", null));
        FakeAppender appender = new()
        {
            Outcome = GanttRowBatchOutcome.Ok(1, 1, true, true, [landed.Value]),
        };
        IReadOnlyList<GanttRowId>? armed = null;

        PasteActivitiesCommand.Run(
            clipboard,
            appender,
            new FakeSelector(),
            forcePreview: false,
            chart: null,
            _ => { },
            _ => { },
            () => { },
            (_, _, _) => null,
            ids => armed = ids);

        Assert.NotNull(armed);
        Assert.Equal<GanttRowId>([landed], armed);
    }

    [Fact]
    public void Written_id_texts_that_do_not_parse_are_skipped()
    {
        GanttRowId valid = GanttRowId.New();

        IReadOnlyList<GanttRowId> ids = PasteActivitiesCommand.ParseWrittenIds(
            [valid.Value, "not-an-id", string.Empty]);

        Assert.Equal<GanttRowId>([valid], ids);
    }

    [Fact]
    public void Low_confidence_text_opens_the_preview_and_cancel_writes_nothing()
    {
        FakeClipboard clipboard = new(
            ClipboardPayloadRead.ForSuccess(
                "Code\tDescription\tStart\tFinish\nA-1\tDesign\t2024-01-01\t2024-01-05",
                null));
        FakeAppender appender = new();
        int previews = 0;

        PasteActivitiesCommand.Run(
            clipboard,
            appender,
            new FakeSelector(),
            forcePreview: false,
            chart: null,
            _ => { },
            _ => { },
            () => { },
            (_, _, _) =>
            {
                previews++;
                return null;
            });

        Assert.Equal(1, previews);
        Assert.Empty(appender.Rows);
    }

    [Fact]
    public void The_forced_preview_can_choose_the_rows()
    {
        FakeClipboard clipboard = new(
            ClipboardPayloadRead.ForSuccess("Design\t2024-01-01\t2024-01-05", null));
        FakeAppender appender = new();
        int previews = 0;

        PasteActivitiesCommand.Run(
            clipboard,
            appender,
            new FakeSelector(),
            forcePreview: true,
            chart: null,
            _ => { },
            _ => { },
            () => { },
            (initial, _, _) =>
            {
                previews++;
                return [.. initial.IncludedRows.Select(row => row.Dto).OfType<GanttRowDto>()];
            });

        Assert.Equal(1, previews);
        _ = Assert.Single(appender.Rows);
    }

    [Fact]
    public void Html_is_the_fallback_when_the_text_payload_is_not_a_table()
    {
        const string html =
            "<table><tr><td>Design</td><td>2024-01-01</td><td>2024-01-05</td></tr></table>";
        FakeClipboard clipboard = new(
            ClipboardPayloadRead.ForSuccess("not a table", html));
        FakeAppender appender = new();

        PasteActivitiesCommand.Run(
            clipboard,
            appender,
            new FakeSelector(),
            forcePreview: false,
            chart: null,
            _ => { },
            _ => { },
            () => { },
            (_, _, _) => null);

        _ = Assert.Single(appender.Rows);
        Assert.Equal("Design", appender.Rows[0].Description);
    }

    [Fact]
    public void An_empty_clipboard_presents_the_typed_message()
    {
        FakeClipboard clipboard = new(ClipboardPayloadRead.ForFailure("clipboard-empty"));
        List<string> presented = [];
        FakeAppender appender = new();

        PasteActivitiesCommand.Run(
            clipboard,
            appender,
            new FakeSelector(),
            forcePreview: false,
            chart: null,
            presented.Add,
            _ => { },
            () => { },
            (_, _, _) => null);

        Assert.Empty(appender.Rows);
        Assert.Contains(
            presented,
            message => message.Contains("clipboard is empty", StringComparison.OrdinalIgnoreCase));
    }

    [Fact]
    public void A_partial_write_arms_undo_for_the_landed_rows_and_refreshes()
    {
        GanttRowId landed = GanttRowId.New();
        FakeClipboard clipboard = new(
            ClipboardPayloadRead.ForSuccess("Design\t2024-01-01\t2024-01-05", null));
        FakeAppender appender = new()
        {
            Outcome = GanttRowBatchOutcome.Refused(
                GanttRowBatchRefusalReason.PartialWrite,
                [landed.Value]),
        };
        IReadOnlyList<GanttRowId>? armed = null;
        List<string> presented = [];
        int refreshes = 0;

        PasteActivitiesCommand.Run(
            clipboard,
            appender,
            new FakeSelector(),
            forcePreview: false,
            chart: null,
            presented.Add,
            _ => { },
            () => refreshes++,
            (_, _, _) => null,
            ids => armed = ids);

        Assert.NotNull(armed);
        Assert.Equal<GanttRowId>([landed], armed);
        Assert.Equal(1, refreshes);
        Assert.Contains(
            presented,
            message => message.Contains("Only some rows", StringComparison.OrdinalIgnoreCase));
    }

    [Fact]
    public void A_refused_batch_presents_the_outcome_and_does_not_celebrate()
    {
        FakeClipboard clipboard = new(
            ClipboardPayloadRead.ForSuccess("Design\t2024-01-01\t2024-01-05", null));
        FakeAppender appender = new()
        {
            Outcome = GanttRowBatchOutcome.Refused(GanttRowBatchRefusalReason.TargetProtected),
        };
        List<string> presented = [];
        List<string> statuses = [];
        int refreshes = 0;

        PasteActivitiesCommand.Run(
            clipboard,
            appender,
            new FakeSelector(),
            forcePreview: false,
            chart: null,
            presented.Add,
            statuses.Add,
            () => refreshes++,
            (_, _, _) => null);

        Assert.Empty(statuses);
        Assert.Equal(0, refreshes);
        Assert.Contains(
            presented,
            message => message.Contains("protected", StringComparison.OrdinalIgnoreCase));
    }

    [Fact]
    public void Too_many_rows_is_refused_before_the_preview()
    {
        string line = "A\t2024-01-01\t2024-01-05";
        string text = string.Join('\n', Enumerable.Repeat(line, PasteLimits.MaxRows + 1));
        FakeClipboard clipboard = new(ClipboardPayloadRead.ForSuccess(text, null));
        List<string> presented = [];

        PasteActivitiesCommand.Run(
            clipboard,
            new FakeAppender(),
            new FakeSelector(),
            forcePreview: false,
            chart: null,
            presented.Add,
            _ => { },
            () => { },
            (_, _, _) => null);

        Assert.Contains(
            presented,
            message => message.Contains("smaller batches", StringComparison.OrdinalIgnoreCase));
    }

    [Fact]
    public void A_clipboard_with_no_text_is_never_reported_as_empty()
    {
        string message = PasteActivitiesCommand.TranslateClipboardFailure("clipboard-no-text-formats");

        Assert.Contains("does not contain text", message, StringComparison.OrdinalIgnoreCase);
        Assert.DoesNotContain("is empty", message, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public void A_date_only_clip_runs_the_quick_path()
    {
        // Live 2026-12-04: a two-column Start/Finish clip was refused with the generic
        // "two-to-four-column activity list" sentence. The description is optional when dates are
        // mapped (owner ruling), so the clip is a complete payload and never reaches the dialog.
        PasteParseResult result = ActivityPasteParser.Parse("Start\tFinish\n2025-01-10\t2025-08-10");

        Assert.Null(result.Refusal);
        Assert.True(result.IsHighConfidence, string.Join("|", result.PreviewReasons));
        Assert.Equal(1, result.Summary.RowsToWrite);
    }

    [Fact]
    public void A_clip_without_dates_still_names_the_missing_date_column()
    {
        // The parser's own sentence is what the dialog shows, so a refusal the user can act on is
        // never replaced by the generic column-count wording.
        PasteParseResult result = ActivityPasteParser.Parse("Description\tActivity ID\nDesign\tA-1");

        Assert.Equal(PasteRefusalKind.UnsupportedFormat, result.Refusal);
        Assert.Equal("The header has no start or finish column.", result.RefusalMessage);
        Assert.Equal(
            "The header has no start or finish column.",
            PasteActivitiesCommand.TranslateRefusal(result));
    }

    [Fact]
    public void An_unreadable_format_is_not_reported_as_an_empty_clipboard()
    {
        string message = PasteActivitiesCommand.TranslateClipboardFailure(
            "clipboard-format-unavailable:0x000D");

        Assert.Contains("could not read", message, StringComparison.OrdinalIgnoreCase);
        Assert.DoesNotContain("is empty", message, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public void The_prefetched_payload_is_replayed_unchanged()
    {
        ClipboardPayloadRead payload = ClipboardPayloadRead.ForSuccess(
            "Design\t2024-01-01\t2024-01-05",
            null);
        PrefetchedClipboardPayload reader = new(payload);

        Assert.Same(payload, reader.ReadPayload());
    }

    [Fact]
    public void The_quick_path_decision_is_traced_with_its_reasons()
    {
        List<string> traced = [];

        PasteActivitiesCommand.Run(
            new FakeClipboard(ClipboardPayloadRead.ForSuccess("Design\t2024-01-01\t2024-01-05", null)),
            new FakeAppender(),
            new FakeSelector(),
            forcePreview: false,
            chart: null,
            _ => { },
            _ => { },
            () => { },
            (_, _, _) => null,
            armUndo: null,
            traced.Add);

        string record = Assert.Single(traced);
        Assert.Contains("gantt.paste decision=silent", record, StringComparison.Ordinal);
        Assert.Contains("high=True", record, StringComparison.Ordinal);
    }

    [Fact]
    public void A_forced_preview_is_traced_as_forced()
    {
        List<string> traced = [];

        PasteActivitiesCommand.Run(
            new FakeClipboard(ClipboardPayloadRead.ForSuccess("Design\t2024-01-01\t2024-01-05", null)),
            new FakeAppender(),
            new FakeSelector(),
            forcePreview: true,
            chart: null,
            _ => { },
            _ => { },
            () => { },
            (_, _, _) => null,
            armUndo: null,
            traced.Add);

        string record = Assert.Single(traced);
        Assert.Contains("decision=preview forced=True", record, StringComparison.Ordinal);
    }

    private sealed class FakeClipboard(ClipboardPayloadRead read) : IClipboardPayloadReader
    {
        public ClipboardPayloadRead ReadPayload() => read;
    }

    private sealed class FakeAppender : IGanttRowBatchAppender
    {
        public List<GanttRowDto> Rows { get; } = [];

        public GanttRowBatchOutcome Outcome { get; init; } =
            GanttRowBatchOutcome.Ok(1, 1, true, true, []);

        public GanttRowBatchOutcome InsertMany(
            IReadOnlyList<GanttRowDto> rows,
            GanttChartRef? chart = null)
        {
            Rows.AddRange(rows);
            return Outcome;
        }
    }

    private sealed class FakeSelector : IInsertedRowSelector
    {
        public int? LastBodyIndex { get; private set; }

        public void SelectBodyRow(int bodyIndex, GanttChartRef? chart = null) =>
            LastBodyIndex = bodyIndex;

        public void SelectBodyCell(int bodyIndex, GanttChartRef? chart = null) =>
            LastBodyIndex = bodyIndex;
    }
}
