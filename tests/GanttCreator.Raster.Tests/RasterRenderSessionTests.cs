using GanttCreator.Core;
using GanttCreator.Core.Operations;
using GanttCreator.Core.Scene;

namespace GanttCreator.Raster.Tests;

/// <summary>
/// The R9.1 resumable render session: chunk-size pixel determinism, one-time
/// result ownership, and fake-clock cancellation/deadline refusals.
/// </summary>
/// <remarks>
/// Every scene here is text-free, so the suite runs in the routine gate without
/// the Office cloud fonts. The fake clock makes cancellation and deadline
/// deterministic without a sleep.
/// </remarks>
public sealed class RasterRenderSessionTests
{
    private static readonly ColourHex _blue = ColourHex.Parse("#3366CC");
    private static readonly ColourHex _red = ColourHex.Parse("#CC3333");
    private static readonly ColourHex _black = ColourHex.Parse("#000000");
    private static readonly ColourHex _white = ColourHex.Parse("#FFFFFF");

    private static readonly PixelDimensions _square = new(100, 100);

    /// <summary>
    /// The chunk size is an internal scheduling detail: the same scene must
    /// produce byte-identical BGRA whether it is drawn one, seven, or sixty-four
    /// primitives at a time.
    /// </summary>
    [Fact]
    public void Chunk_sizes_one_seven_and_sixty_four_produce_identical_bgra()
    {
        GanttScene scene = CreateScene();

        byte[] one = RenderWithChunkSize(scene, 1);
        byte[] seven = RenderWithChunkSize(scene, 7);
        byte[] sixtyFour = RenderWithChunkSize(scene, 64);

        Assert.Equal(one, seven);
        Assert.Equal(one, sixtyFour);
    }

    /// <summary>The final chunk hands the owned result to the caller exactly once.</summary>
    [Fact]
    public void RenderNext_returns_the_result_exactly_once_then_refuses()
    {
        GanttScene scene = CreateScene();
        RasterRenderSession session = new(scene, _square, RasterBackground.Transparent);
        RenderChunkResult only;
        try
        {
            only = session.RenderNext(64);

            Assert.True(only.Complete);
            Assert.NotNull(only.Result);
            Assert.Equal(scene.Primitives.Count, only.PrimitivesDrawn);
            Assert.Equal(scene.Primitives.Count, session.RenderedPrimitiveCount);
            Assert.True(session.IsComplete);

            _ = Assert.Throws<InvalidOperationException>(() => session.RenderNext(1));
        }
        finally
        {
            // The session no longer owns the result after the transfer, so this
            // dispose must not release the caller's bitmap.
            session.Dispose();
        }

        only.Result.Dispose();
    }

    /// <summary>
    /// A cancel request at every chunk boundary aborts with the typed
    /// exception, paints nothing for the aborted chunk, and the caller's
    /// disposal path releases the session so no result escapes.
    /// </summary>
    [Fact]
    public void Cancellation_at_each_chunk_disposes_the_bitmap_and_returns_no_result()
    {
        GanttScene scene = CreateScene();
        for (int preDrawn = 0; preDrawn < scene.Primitives.Count; preDrawn++)
        {
            var clock = new ManualTimeProvider();
            bool cancelRequested = false;
            var budget = new OperationBudget(TimeSpan.FromSeconds(1), clock, () => cancelRequested);

            RasterRenderSession session = new(scene, _square, RasterBackground.Transparent);
            for (int index = 0; index < preDrawn; index++)
            {
                RenderChunkResult chunk = session.RenderNext(1, budget);
                Assert.False(chunk.Complete);
                Assert.Null(chunk.Result);
            }

            cancelRequested = true;
            OperationAbortedException exception = Assert.Throws<OperationAbortedException>(
                () => session.RenderNext(1, budget));

            Assert.Equal(OperationCheckpointDecision.Cancelled, exception.Decision);
            Assert.Equal("raster.primitives", exception.CheckpointName);
            Assert.False(session.IsComplete);
            Assert.Equal(preDrawn, session.RenderedPrimitiveCount);

            // The using/finally arm: once disposed, the session refuses work,
            // proving the bitmap owner is gone rather than leaking a result.
            session.Dispose();
            _ = Assert.Throws<ObjectDisposedException>(() => session.RenderNext(1));
        }
    }

    /// <summary>A deadline reached before the final chunk returns no result.</summary>
    [Fact]
    public void Deadline_before_the_final_chunk_returns_no_result()
    {
        GanttScene scene = CreateScene();
        var clock = new ManualTimeProvider();
        var budget = new OperationBudget(TimeSpan.FromMilliseconds(100), clock);
        using RasterRenderSession session = new(scene, _square, RasterBackground.Transparent);

        RenderChunkResult first = session.RenderNext(1, budget);
        Assert.False(first.Complete);
        Assert.Null(first.Result);

        clock.Advance(TimeSpan.FromMilliseconds(100));
        OperationAbortedException exception = Assert.Throws<OperationAbortedException>(
            () => session.RenderNext(1, budget));

        Assert.Equal(OperationCheckpointDecision.DeadlineExceeded, exception.Decision);
        Assert.Equal("raster.primitives", exception.CheckpointName);
        Assert.False(session.IsComplete);
        Assert.Equal(1, session.RenderedPrimitiveCount);
    }

    /// <summary>A non-positive chunk size is an argument fault, with its parameter named.</summary>
    [Theory]
    [InlineData(0)]
    [InlineData(-1)]
    [InlineData(int.MinValue)]
    public void RenderNext_rejects_non_positive_chunk_sizes(int maxPrimitives)
    {
        GanttScene scene = CreateScene();
        using RasterRenderSession session = new(scene, _square, RasterBackground.Transparent);

        ArgumentOutOfRangeException exception = Assert.Throws<ArgumentOutOfRangeException>(
            () => session.RenderNext(maxPrimitives));

        Assert.Equal("maxPrimitives", exception.ParamName);
    }

    /// <summary>
    /// The pre-R9.1 public facade delegates to the session without changing the
    /// pixels it produces.
    /// </summary>
    [Fact]
    public void RenderAll_matches_SceneRasterRenderer_Render_bytes()
    {
        GanttScene scene = CreateScene();

        using RasterRenderResult expected = SceneRasterRenderer.Render(
            scene,
            _square,
            RasterBackground.Transparent);
        using RasterRenderSession session = new(scene, _square, RasterBackground.Transparent);
        using RasterRenderResult actual = session.RenderAll();

        Assert.Equal(expected.Pixels.ToArray(), actual.Pixels.ToArray());
    }

    private static byte[] RenderWithChunkSize(GanttScene scene, int maxPrimitives)
    {
        using RasterRenderSession session = new(scene, _square, RasterBackground.Transparent);
        RenderChunkResult chunk;
        do
        {
            chunk = session.RenderNext(maxPrimitives);
        }
        while (!chunk.Complete);

        using RasterRenderResult result = chunk.Result!;
        return result.Pixels.ToArray();
    }

    private static GanttScene CreateScene()
    {
        ScenePrimitive[] primitives =
        [
            new SceneRect(
                "background",
                SceneOwnerId.Chart,
                ZLayer.Background,
                new RectD(0, 0, 100, 100),
                new SceneStyle("Fixture", fillColour: _white)),
            new SceneRect(
                "body",
                SceneOwnerId.Chart,
                ZLayer.ActivityBody,
                new RectD(10, 20, 30, 20),
                new SceneStyle("Fixture", fillColour: _blue)),
            new SceneRect(
                "second",
                SceneOwnerId.Chart,
                ZLayer.ActivityBody,
                new RectD(55, 20, 30, 20),
                new SceneStyle("Fixture", fillColour: _red)),
            new SceneLine(
                "grid",
                SceneOwnerId.Chart,
                ZLayer.Grid,
                new PointD(0, 50),
                new PointD(100, 50),
                new SceneStyle("Fixture", strokeColour: _black, outlineWidthPt: 1)),
            new ScenePolygon(
                "milestone",
                SceneOwnerId.Chart,
                ZLayer.Milestone,
                [new PointD(70, 60), new PointD(75, 65), new PointD(70, 70), new PointD(65, 65)],
                new SceneStyle("Fixture", fillColour: _black)),
            new SceneRect(
                "overlay",
                SceneOwnerId.Chart,
                ZLayer.CriticalOverlay,
                new RectD(20, 75, 30, 10),
                new SceneStyle("Fixture", fillColour: _red)),
            new SceneGroup("group", SceneOwnerId.Chart, ZLayer.Label, ["body"]),
        ];

        SceneCreationOutcome outcome = GanttScene.TryCreate(
            new RectD(0, 0, 100, 100),
            new RectD(0, 0, 100, 100),
            primitives,
            []);
        Assert.True(outcome.Succeeded, $"The fixture scene was refused: {outcome.Refusal}.");
        return outcome.Scene!;
    }

    /// <summary>
    /// The same milliseconds-per-timestamp-unit clock the Core budget tests use:
    /// elapsed time is exact and total, and no test touches the system clock.
    /// </summary>
    private sealed class ManualTimeProvider : TimeProvider
    {
        private DateTimeOffset _utcNow = new(2026, 12, 10, 10, 0, 0, TimeSpan.Zero);
        private long _timestamp;

        /// <inheritdoc />
        public override DateTimeOffset GetUtcNow() => _utcNow;

        /// <inheritdoc />
        public override long GetTimestamp() => _timestamp;

        /// <inheritdoc />
        public override long TimestampFrequency => 1000;

        /// <summary>Moves the clock forward.</summary>
        /// <param name="duration">The amount to advance.</param>
        public void Advance(TimeSpan duration)
        {
            _timestamp += (long)duration.TotalMilliseconds;
            _utcNow += duration;
        }
    }
}
