using System.Diagnostics.CodeAnalysis;
using System.Windows.Forms;
using GanttCreator.Core;
using GanttCreator.Core.Operations;
using GanttCreator.Core.Scene;
using GanttCreator.Office;
using GanttCreator.Raster;

namespace GanttCreator.AddIn.Tests;

/// <summary>
/// R9.1 acceptance pins for the chunked export driver: one shared stage machine,
/// host-posted render chunks, the modeless cancel/deadline outcome, and exactly one
/// boundary report for an unexpected continuation exception. Every arm is host-free:
/// the scene carries no text, so the session resolves no pinned faces, and the
/// encode/write seams are in-memory.
/// </summary>
[Collection("OfficeBuildInfo")]
public sealed class ExportPngChunkedTests
{
    /// <summary>130 primitives at 64 per chunk is exactly three chunks.</summary>
    private const int _scenePrimitives = 130;

    private static readonly RectD _bounds = new(0, 0, 100, 50);

    [Fact]
    public void An_inline_continuation_completes_the_export_with_the_same_outcome_as_Run()
    {
        GanttScene scene = RectScene();

        ExportPngOutcome run = ExportPngCommand.Run(
            Request(scene),
            _ => { },
            message => Assert.Fail(message));

        ExportPngOutcome? chunked = null;
        ExportPngCommand.RunChunked(
            Request(scene),
            new InlineContinuation(),
            result => chunked = result);

        Assert.True(run.Succeeded);
        Assert.Equal(run, chunked);
    }

    [Fact]
    public void Cancelling_after_two_chunks_produces_the_silent_cancelled_outcome()
    {
        GanttScene scene = RectScene();
        RecordingProgressView view = new();
        CancellingContinuation continuation = new(view, cancelAfterPosts: 3);
        ExportPngOutcome? outcome = null;
        int writes = 0;

        ExportPngCommand.RunChunked(
            Request(
                scene,
                writeBudgeted: (_, _, _) =>
                {
                    writes++;
                    return OkWrite();
                }),
            continuation,
            result => outcome = result,
            () => view);

        continuation.Drain();

        Assert.NotNull(outcome);
        Assert.True(outcome!.Cancelled);
        Assert.False(outcome.Succeeded);
        Assert.False(outcome.TimedOut);
        Assert.Empty(outcome.Message);
        Assert.Equal(0, writes);
        Assert.Equal(1, view.Shows);
        Assert.Equal(1, view.Closes);
    }

    [Fact]
    public void A_deadline_after_one_chunk_produces_the_timed_out_outcome_and_no_file()
    {
        GanttScene scene = RectScene();
        RecordingProgressView view = new();
        ManualTimeProvider clock = new();
        DeadlineContinuation continuation = new(clock, deadlineTicks: 6 * 60 * 1000);
        ExportPngOutcome? outcome = null;
        int writes = 0;

        ExportPngCommand.RunChunked(
            Request(
                scene,
                writeBudgeted: (_, _, _) =>
                {
                    writes++;
                    return OkWrite();
                }),
            continuation,
            result => outcome = result,
            () => view,
            clock: clock);

        continuation.Drain();

        Assert.NotNull(outcome);
        Assert.True(outcome!.TimedOut);
        Assert.False(outcome.Cancelled);
        Assert.False(outcome.Succeeded);
        Assert.Equal(
            "The export took too long and stopped before anything was saved.",
            outcome.Message);
        Assert.Equal(0, writes);
        Assert.Equal(1, view.Shows);
        Assert.Equal(1, view.Closes);
    }

    [Fact]
    public void The_progress_form_is_shown_and_closed_on_success_cancel_timeout_and_failure()
    {
        GanttScene scene = RectScene();

        (RecordingProgressView View, ExportPngOutcome Outcome) success =
            RunArm(Request(scene), new RecordingContinuation());
        Assert.True(success.Outcome.Succeeded);
        Assert.True(success.View.Refreshes >= 1);
        Assert.Contains("Encoding the PNG...", success.View.Stages);
        Assert.Contains("Saving the PNG...", success.View.Stages);

        RecordingProgressView cancelView = new();
        (RecordingProgressView View, ExportPngOutcome Outcome) cancelled =
            RunArm(Request(scene), new CancellingContinuation(cancelView, cancelAfterPosts: 3), cancelView);
        Assert.True(cancelled.Outcome.Cancelled);

        RecordingProgressView timeoutView = new();
        ManualTimeProvider clock = new();
        (RecordingProgressView View, ExportPngOutcome Outcome) timedOut = RunArm(
            Request(scene),
            new DeadlineContinuation(clock, deadlineTicks: 6 * 60 * 1000),
            timeoutView,
            clock);
        Assert.True(timedOut.Outcome.TimedOut);

        RecordingProgressView failureView = new();
        (RecordingProgressView View, ExportPngOutcome Outcome) failed = RunArm(
            Request(
                scene,
                writeBudgeted: (_, _, _) =>
                    new PngWriteOutcome(false, PngWriteRefusal.WriteFailed, "storage", "record")),
            new RecordingContinuation(),
            failureView);
        Assert.Equal(ExportPngRefusal.WriteRefused, failed.Outcome.Refusal);

        foreach ((RecordingProgressView view, ExportPngOutcome outcome) in
            new[] { success, cancelled, timedOut, failed })
        {
            Assert.True(outcome.Refusal is null || outcome.Refusal == ExportPngRefusal.WriteRefused);
            Assert.Equal(1, view.Shows);
            Assert.Equal(1, view.Closes);
            Assert.True(view.Refreshes >= 1);
        }
    }

    [Fact]
    public void Cancelling_during_the_encode_stops_the_clipboard_delivery()
    {
        GanttScene scene = RectScene();
        RecordingProgressView view = new();
        int placed = 0;
        ExportPngRequest request = Request(
            scene,
            encodeBudgeted: (result, budget) =>
            {
                PngExportBytes png = PngExportEncoder.Encode(result, budget);
                view.Cancel();
                return png;
            }) with
        {
            Target = PngExportTarget.Clipboard,
            Clipboard = _ =>
            {
                placed++;
                return new PngClipboardOutcome(true, null);
            },
        };

        (_, ExportPngOutcome outcome) = RunArm(request, new RecordingContinuation(), view);

        Assert.True(outcome.Cancelled);
        Assert.Equal(0, placed);
    }

    /// <summary>CR08 host-free: a cancel pressed during the encode is honoured before the
    /// file write too — no write, no folder persist, silent cancelled outcome.</summary>
    [Fact]
    public void Cancelling_during_the_encode_stops_the_file_write_and_persist()
    {
        GanttScene scene = RectScene();
        RecordingProgressView view = new();
        int writes = 0;
        int persists = 0;
        ExportPngRequest request = Request(
            scene,
            encodeBudgeted: (result, budget) =>
            {
                PngExportBytes png = PngExportEncoder.Encode(result, budget);
                view.Cancel();
                return png;
            },
            writeBudgeted: (png, path, budget) =>
            {
                // Mirror the real writer's first checkpoint (png.write.before).
                OperationCheckpointResult checkpoint = budget.Checkpoint("png.write.before");
                if (checkpoint.ShouldAbort)
                {
                    return new PngWriteOutcome(
                        false, PngWriteRefusal.Cancelled, "cancelled", "record");
                }

                writes++;
                return OkWrite();
            },
            persistFolder: _ => persists++);

        (_, ExportPngOutcome outcome) = RunArm(request, new RecordingContinuation(), view);

        Assert.True(outcome.Cancelled);
        Assert.Equal(0, writes);
        Assert.Equal(0, persists);
    }

    /// <summary>CR08 host-free: the progress seam repaints once per chunk (plus the initial
    /// show) and names each stage in order.</summary>
    [Fact]
    public void The_progress_view_repaints_per_chunk_and_names_each_stage()
    {
        GanttScene scene = RectScene();

        (RecordingProgressView view, ExportPngOutcome outcome) =
            RunArm(Request(scene), new RecordingContinuation());

        Assert.True(outcome.Succeeded);
        // 130 primitives at 64 per chunk = 3 chunks, plus the initial show paint.
        Assert.Equal(4, view.Refreshes);
        Assert.Equal(["Encoding the PNG...", "Saving the PNG..."], view.Stages);
    }

    [Fact]
    public void The_real_progress_form_reports_a_cancel_click_and_disables_its_button()
    {
        RunOnStaThread(() =>
        {
            using ExportProgressForm form = new();
            form.Show();
            Button cancel = form.Controls.OfType<Button>().Single();
            Label message = form.Controls.OfType<Label>().Single();
            Assert.Equal("Cancel", cancel.Text);
            Assert.True(cancel.Enabled);
            Assert.Same(cancel, form.CancelButton);

            cancel.PerformClick();

            Assert.True(form.CancelRequested);
            Assert.False(cancel.Enabled);
            Assert.Equal("Cancelling...", cancel.Text);
            Assert.StartsWith("Cancelling.", message.Text, StringComparison.Ordinal);

            form.SetStage("Encoding the PNG...");
            Assert.Equal("Encoding the PNG...", message.Text);
            form.Close();
        });
    }

    [Fact]
    public void The_host_continuation_posts_once_per_chunk_and_never_blocks()
    {
        GanttScene scene = RectScene();
        RecordingContinuation continuation = new();
        ExportPngOutcome? outcome = null;

        ExportPngCommand.RunChunked(
            Request(scene),
            continuation,
            result => outcome = result,
            () => new RecordingProgressView());

        // The synchronous prefix has returned after posting exactly one chunk; the
        // render has not run, so the caller's thread is free (the live hop is
        // ExcelAsyncUtil.QueueAsMacro, which returns immediately).
        Assert.Equal(1, continuation.Posts);
        Assert.Null(outcome);

        continuation.Drain();

        Assert.Equal(3, continuation.Posts);
        Assert.NotNull(outcome);
        Assert.True(outcome!.Succeeded);
    }

    [Fact]
    public void An_exception_in_a_continuation_is_reported_to_the_command_boundary_once()
    {
        GanttScene scene = RectScene();
        List<string> presented = [];
        CommandBoundary boundary = new(TimeProvider.System, presented.Add);
        RecordingContinuation continuation = new();
        RecordingProgressView view = new();
        ExportPngOutcome? outcome = null;
        int completions = 0;

        ExportPngCommand.RunChunked(
            Request(
                scene,
                encodeBudgeted: (_, _) => throw new InvalidOperationException("encode exploded")),
            continuation,
            result =>
            {
                completions++;
                outcome = result;
            },
            () => view,
            boundary);

        continuation.Drain();

        Assert.Equal(1, completions);
        Assert.NotNull(outcome);
        Assert.Equal(ExportPngRefusal.UnexpectedFailure, outcome!.Refusal);
        Assert.Empty(outcome.Message);
        Assert.Single(presented);
        Assert.Equal(1, view.Shows);
        Assert.Equal(1, view.Closes);
    }

    /// <summary>CR07a: a throw from the FIRST continuation post routes through Fail, so the
    /// session is disposed, the boundary reports once, and the guard is released.</summary>
    [Fact]
    public void A_throwing_first_post_is_contained_and_releases_the_guard()
    {
        GanttScene scene = RectScene();
        List<string> presented = [];
        CommandBoundary boundary = new(TimeProvider.System, presented.Add);
        RecordingProgressView view = new();
        ExportPngOutcome? outcome = null;
        int completions = 0;

        ExportPngCommand.RunChunked(
            Request(scene),
            new ThrowingContinuation(),
            result =>
            {
                completions++;
                outcome = result;
            },
            () => view,
            boundary);

        Assert.Equal(1, completions);
        Assert.NotNull(outcome);
        Assert.Equal(ExportPngRefusal.UnexpectedFailure, outcome!.Refusal);
        Assert.Single(presented);
        Assert.Equal(1, view.Shows);
        Assert.Equal(1, view.Closes);

        // The guard was released: a fresh export runs to success.
        RecordingContinuation continuation = new();
        ExportPngOutcome? second = null;
        ExportPngCommand.RunChunked(
            Request(scene),
            continuation,
            result => second = result,
            () => new RecordingProgressView(),
            boundary);
        continuation.Drain();
        Assert.NotNull(second);
        Assert.True(second!.Succeeded);
    }

    /// <summary>CR07a: a second chunked invocation while one is in flight is refused with
    /// AlreadyRunning and never reaches preflight; after completion a new export runs.</summary>
    [Fact]
    public void A_second_invocation_while_one_is_running_is_refused()
    {
        GanttScene scene = RectScene();
        RecordingContinuation continuation = new();
        RecordingProgressView firstView = new();
        RecordingProgressView secondView = new();
        ExportPngOutcome? first = null;
        ExportPngOutcome? second = null;

        ExportPngCommand.RunChunked(
            Request(scene),
            continuation,
            result => first = result,
            () => firstView);
        Assert.Null(first);

        ExportPngCommand.RunChunked(
            Request(scene),
            continuation,
            result => second = result,
            () => secondView);

        Assert.NotNull(second);
        Assert.Equal(ExportPngRefusal.AlreadyRunning, second!.Refusal);
        Assert.Contains("already running", second.Message, StringComparison.Ordinal);
        Assert.Equal(0, secondView.Shows);

        continuation.Drain();
        Assert.NotNull(first);
        Assert.True(first!.Succeeded);

        RecordingContinuation thirdContinuation = new();
        ExportPngOutcome? third = null;
        ExportPngCommand.RunChunked(
            Request(scene),
            thirdContinuation,
            result => third = result,
            () => new RecordingProgressView());
        thirdContinuation.Drain();
        Assert.NotNull(third);
        Assert.True(third!.Succeeded);
    }

    /// <summary>CR07b (ARCHITECTURE §1): a workbook switch mid-export does not disturb the
    /// committed file delivery or the single terminal outcome; the folder persist is decided
    /// exactly once, at delivery, by the origin-bound delegate (CR04 proof point 4). The
    /// <c>switched</c> flag is consumed by that production delegate's probes (D2): after the
    /// switch the generation has advanced and another chart is active, so the persist is
    /// skipped with its trace while the committed write still stands.</summary>
    [Fact]
    public void A_workbook_switch_mid_export_still_delivers_and_skips_the_persist_at_delivery()
    {
        GanttScene scene = RectScene();
        GanttChartRef chart = new(GanttChartId.New(), "SheetA", "tblGanttData");
        GanttChartRef other = new(GanttChartId.New(), "SheetB", "tblGanttData_2");
        bool switched = false;
        int persistCalls = 0;
        List<string> traces = [];
        int writes = 0;
        RecordingContinuation continuation = new();
        ExportPngOutcome? outcome = null;

        Action<string?> persistFolder = ExportPngCommand.CreateOriginBoundPersistFolder(
            originGeneration: 7,
            chart,
            currentGeneration: () => switched ? 8 : 7,
            resolveActiveChart: () => switched ? other : chart,
            persist: _ => persistCalls++,
            trace: traces.Add);

        ExportPngCommand.RunChunked(
            Request(
                scene,
                writeBudgeted: (_, _, _) =>
                {
                    writes++;
                    return OkWrite();
                },
                persistFolder: persistFolder),
            continuation,
            result => outcome = result,
            () => new RecordingProgressView());

        // Simulate the switch after the first chunk is posted, before delivery. The
        // origin-bound delegate reads the flag through its probes at delivery time.
        switched = true;
        continuation.Drain();

        Assert.NotNull(outcome);
        Assert.True(outcome!.Succeeded);
        Assert.Equal(1, writes);
        Assert.Equal(0, persistCalls);
        Assert.Contains("persist skipped reason=workbook-changed", Assert.Single(traces), StringComparison.Ordinal);
    }

    /// <summary>D2 positive control: the origin-bound persist delegate persists exactly once
    /// while the origin is current, and skips (with its trace) once the switch flag flips —
    /// the decision the live <c>RunForExcel</c> wiring makes through the same factory.</summary>
    [Fact]
    public void The_origin_bound_persist_delegate_persists_only_while_the_origin_is_current()
    {
        GanttChartRef chart = new(GanttChartId.New(), "SheetA", "tblGanttData");
        GanttChartRef other = new(GanttChartId.New(), "SheetB", "tblGanttData_2");
        bool switched = false;
        int persistCalls = 0;
        string? persistedFolder = null;
        List<string> traces = [];

        Action<string?> persist = ExportPngCommand.CreateOriginBoundPersistFolder(
            originGeneration: 7,
            chart,
            currentGeneration: () => switched ? 8 : 7,
            resolveActiveChart: () => switched ? other : chart,
            persist: folder =>
            {
                persistCalls++;
                persistedFolder = folder;
            },
            trace: traces.Add);

        persist(@"C:\exports");
        Assert.Equal(1, persistCalls);
        Assert.Equal(@"C:\exports", persistedFolder);
        Assert.Empty(traces);

        switched = true;
        persist(@"C:\exports");
        Assert.Equal(1, persistCalls);
        Assert.Contains("persist skipped reason=workbook-changed", Assert.Single(traces), StringComparison.Ordinal);
    }

    [Fact]
    public void Preflight_and_the_save_dialog_stay_synchronous()
    {
        GanttScene scene = RectScene();
        List<string> order = [];
        RecordingContinuation continuation = new();
        ExportPngOutcome? outcome = null;

        ExportPngRequest request = new(
            Preflight(scene, onRead: () => order.Add("read")),
            PngExportTarget.File,
            ChartRenderCurrent: true,
            EnsureCurrent: null,
            new StubDialog("out.png", () => order.Add("dialog")),
            Clipboard: null,
            InitialDirectory: null,
            PersistFolder: null,
            Render: (s, dimensions, background) =>
            {
                order.Add("render");
                return SceneRasterRenderer.Render(s, dimensions, background);
            },
            Encode: result =>
            {
                order.Add("encode");
                return PngExportEncoder.Encode(result);
            },
            Write: (png, path) =>
            {
                order.Add("write");
                return OkWrite();
            },
            EncodeBudgeted: (result, budget) =>
            {
                order.Add("encode");
                return PngExportEncoder.Encode(result, budget);
            },
            WriteBudgeted: (png, path, budget) =>
            {
                order.Add("write");
                return OkWrite();
            });

        ExportPngCommand.RunChunked(request, continuation, result => outcome = result);

        Assert.Equal(["read", "dialog"], order);
        Assert.Equal(1, continuation.Posts);
        Assert.Null(outcome);

        // CR07a: drain so the in-flight export completes and releases the single-active
        // guard; abandoning it would poison every later chunked test in the process.
        continuation.Drain();
        Assert.NotNull(outcome);
        Assert.True(outcome!.Succeeded);
    }

    [Fact]
    public void A_cancelled_dialog_still_renders_nothing()
    {
        GanttScene scene = RectScene();
        RecordingContinuation continuation = new();
        RecordingProgressView view = new();
        ExportPngOutcome? outcome = null;
        int factories = 0;

        ExportPngCommand.RunChunked(
            Request(scene, dialog: new StubDialog(null)),
            continuation,
            result => outcome = result,
            () =>
            {
                factories++;
                return view;
            });

        Assert.NotNull(outcome);
        Assert.True(outcome!.Cancelled);
        Assert.Equal(0, continuation.Posts);
        Assert.Equal(0, factories);
        Assert.Equal(0, view.Shows);
        Assert.Equal(0, view.Closes);
    }

    /// <summary>P0 clean-PC regression: the gate rewrites an unresolvable family to Arial
    /// (pinned set unavailable), and the chunked session must draw that Arial scene through
    /// the system fallback instead of aborting on the pinned FamilyMismatch refusal. The
    /// gate resolvers are stubbed; the session's own fallback is the production default, so
    /// the test needs the stock Windows Arial face (skipped where absent, like the raster
    /// fallback pins). Before the fix this run ends RenderRefused; after it, it succeeds
    /// and the encoded result's font identity names Arial.</summary>
    [Fact]
    public void A_chunked_export_with_a_gate_substituted_arial_scene_renders_through_the_fallback()
    {
        string arial = Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.Windows), "Fonts", "arial.ttf");
        if (!File.Exists(arial))
        {
            return;
        }

        GanttScene scene = TextScene();
        string? fontIdentity = null;
        ExportPngRequest request = Request(
            scene,
            encodeBudgeted: (result, budget) =>
            {
                fontIdentity = result.Determinism.FontIdentity;
                return PngExportEncoder.Encode(result, budget);
            }) with
        {
            FontResolver = (_, _) => PinnedFontResolution.Refused(PinnedFontRefusal.FontFileMissing, null),
            FallbackFontResolver = (family, _) => PinnedFontResolution.Resolved(
                null!,
                new PinnedFontObservation(family, family, string.Empty, double.NaN, 1000, null, string.Empty)),
        };
        RecordingContinuation continuation = new();
        ExportPngOutcome? outcome = null;

        ExportPngCommand.RunChunked(
            request,
            continuation,
            result => outcome = result,
            () => new RecordingProgressView());
        continuation.Drain();

        Assert.NotNull(outcome);
        Assert.True(outcome!.Succeeded, outcome.Message);
        Assert.Contains("drawn with Arial", outcome.Message, StringComparison.Ordinal);
        Assert.Contains("Arial", fontIdentity, StringComparison.Ordinal);
    }

    private static GanttScene TextScene()
    {
        SceneText text = new(
            "label",
            SceneOwnerId.Chart,
            ZLayer.Label,
            "Hello",
            new RectD(10, 10, 60, 10),
            new SceneStyle(
                "FixtureText",
                fontFamily: "Comic Sans MS",
                fontSizePt: 10,
                textColour: ColourHex.Parse("#000000")),
            GanttTextAlignment.Left);
        SceneCreationOutcome outcome = GanttScene.TryCreate(_bounds, _bounds, [text], []);
        Assert.True(outcome.Succeeded);
        return outcome.Scene!;
    }

    private static (RecordingProgressView View, ExportPngOutcome Outcome) RunArm(
        ExportPngRequest request,
        IDrainingContinuation continuation,
        RecordingProgressView? view = null,
        TimeProvider? clock = null)
    {
        view ??= new RecordingProgressView();
        ExportPngOutcome? outcome = null;
        ExportPngCommand.RunChunked(
            request,
            continuation,
            result => outcome = result,
            () => view,
            clock: clock);
        continuation.Drain();

        Assert.NotNull(outcome);
        return (view, outcome!);
    }

    private static ExportPngRequest Request(
        GanttScene scene,
        PngEncodeBudgeted? encodeBudgeted = null,
        PngWriteBudgeted? writeBudgeted = null,
        ISaveFileDialogPort? dialog = null,
        Action<string?>? persistFolder = null)
    {
        return new ExportPngRequest(
            Preflight(scene),
            PngExportTarget.File,
            ChartRenderCurrent: true,
            EnsureCurrent: null,
            dialog ?? new StubDialog("out.png"),
            Clipboard: null,
            InitialDirectory: null,
            PersistFolder: persistFolder,
            Render: (s, dimensions, background) => SceneRasterRenderer.Render(s, dimensions, background),
            Encode: static result => PngExportEncoder.Encode(result),
            Write: static (png, path) => OkWrite(),
            TechnicalRecord: null,
            FontResolver: null,
            EncodeBudgeted: encodeBudgeted
                ?? (static (result, budget) => PngExportEncoder.Encode(result, budget)),
            WriteBudgeted: writeBudgeted
                ?? (static (png, path, budget) => OkWrite()));
    }

    private static PngWriteOutcome OkWrite() => new(true, null, "written", "record");

    private static EditableExportPreflightRequest Preflight(
        GanttScene scene,
        Action? onRead = null) =>
        new(
            new ChartScopedTableReader(new StubTableReader(onRead), GanttChartContract.DefaultChart),
            new StubConfigReader(),
            new StubMeasurement(),
            (_, _, _, _, _) => SceneBuildRequestOutcome.Ok(new SceneBuildRequest()),
            (_, _, _) => new ExportBoundsOutcome(new ExportBounds(_bounds), null, null, scene));

    private static GanttScene RectScene()
    {
        List<ScenePrimitive> primitives = [];
        for (int index = 0; index < _scenePrimitives; index++)
        {
            primitives.Add(new SceneRect(
                $"rect-{index}",
                SceneOwnerId.Chart,
                ZLayer.ActivityBody,
                new RectD(index % 90, index % 45, 5, 3),
                new SceneStyle("Fixture", fillColour: ColourHex.Parse("#3366CC"))));
        }

        SceneCreationOutcome outcome = GanttScene.TryCreate(_bounds, _bounds, primitives, []);
        Assert.True(outcome.Succeeded);
        return outcome.Scene!;
    }

    private interface IDrainingContinuation : IExportContinuation
    {
        void Drain();
    }

    private sealed class ThrowingContinuation : IExportContinuation
    {
        public void Post(Action continuation) =>
            throw new InvalidOperationException("The host refused the first post.");
    }

    private sealed class RecordingContinuation : IDrainingContinuation
    {
        private readonly Queue<Action> _posted = new();

        public int Posts { get; private set; }

        public void Post(Action continuation)
        {
            Posts++;
            _posted.Enqueue(continuation);
        }

        public void Drain()
        {
            while (_posted.Count > 0)
            {
                _posted.Dequeue()();
            }
        }
    }

    private sealed class CancellingContinuation : IDrainingContinuation
    {
        private readonly RecordingProgressView _view;
        private readonly int _cancelAfterPosts;
        private readonly Queue<Action> _posted = new();

        public CancellingContinuation(RecordingProgressView view, int cancelAfterPosts)
        {
            _view = view;
            _cancelAfterPosts = cancelAfterPosts;
        }

        public int Posts { get; private set; }

        public void Post(Action continuation)
        {
            Posts++;
            if (Posts >= _cancelAfterPosts)
            {
                _view.Cancel();
            }

            _posted.Enqueue(continuation);
        }

        public void Drain()
        {
            while (_posted.Count > 0)
            {
                _posted.Dequeue()();
            }
        }
    }

    private sealed class DeadlineContinuation : IDrainingContinuation
    {
        private readonly ManualTimeProvider _clock;
        private readonly long _deadlineTicks;
        private readonly Queue<Action> _posted = new();

        public DeadlineContinuation(ManualTimeProvider clock, long deadlineTicks)
        {
            _clock = clock;
            _deadlineTicks = deadlineTicks;
        }

        public int Posts { get; private set; }

        public void Post(Action continuation)
        {
            Posts++;
            if (Posts == 2)
            {
                _clock.Timestamp = _deadlineTicks;
            }

            _posted.Enqueue(continuation);
        }

        public void Drain()
        {
            while (_posted.Count > 0)
            {
                _posted.Dequeue()();
            }
        }
    }

    [SuppressMessage("Design", "CA1031: Do not catch general exception types",
        Justification = "Any STA-thread exception must be marshaled back to the test thread and is rethrown via the task.")]
    private static void RunOnStaThread(Action action)
    {
        var tcs = new TaskCompletionSource();
        var thread = new Thread(() =>
        {
            try
            {
                action();
                tcs.SetResult();
            }
            catch (Exception ex)
            {
                tcs.SetException(ex);
            }
        })
        {
            IsBackground = true,
        };
        thread.SetApartmentState(ApartmentState.STA);
        thread.Start();
        thread.Join(TimeSpan.FromSeconds(10));
        tcs.Task.GetAwaiter().GetResult();
    }

    private sealed class RecordingProgressView : IExportProgressView
    {
        public int Shows { get; private set; }

        public int Closes { get; private set; }

        public int Refreshes { get; private set; }

        public List<string> Stages { get; } = [];

        public bool CancelRequested { get; private set; }

        public void Show() => Shows++;

        public void Refresh() => Refreshes++;

        public void SetStage(string message) => Stages.Add(message);

        public void Close() => Closes++;

        public void Cancel() => CancelRequested = true;
    }

    /// <summary>One thousand ticks per second makes each tick one millisecond.</summary>
    private sealed class ManualTimeProvider : TimeProvider
    {
        public long Timestamp { get; set; }

        public override long TimestampFrequency => 1_000;

        public override long GetTimestamp() => Timestamp;
    }

    private sealed class StubDialog(string? path, Action? onPick = null) : ISaveFileDialogPort
    {
        public string? PickPath(string suggestedFileName, string? initialDirectory)
        {
            onPick?.Invoke();
            return path;
        }
    }

    private sealed class StubTableReader(Action? onRead = null) : IGanttTableReader
    {
        public GanttTableReadOutcome Read(GanttChartRef? chart) => ReadPlain();

        public GanttTableReadOutcome Read(GanttChartRef? chart, IReadOnlyList<int> rowNumbers) => ReadPlain();

        private GanttTableReadOutcome ReadPlain()
        {
            onRead?.Invoke();
            return GanttTableReadOutcome.Ok([]);
        }
    }

    private sealed class StubConfigReader : IConfigCatalogueReader
    {
        public ConfigSchemaObservation? ObserveSchema() => null;

        public ConfigReadOutcome Read() => ConfigReadOutcome.Ok(
            "wb-id",
            new Dictionary<string, string>(),
            GanttStyleRegistry.Empty,
            new Dictionary<string, double>());
    }

    private sealed class StubMeasurement : IPanelGridMeasurementPort
    {
        public PanelGridOutcome Measure(
            IReadOnlyList<string> includedColumns,
            IReadOnlyList<double>? rowHeights = null,
            GanttChartRef? chart = null) =>
            PanelGridOutcome.Ok(
                PanelCellGrid.TryCreate(
                    [new PanelColumn("Type", 60.0)],
                    [15.0],
                    15.0,
                    null).Grid!);
    }
}
