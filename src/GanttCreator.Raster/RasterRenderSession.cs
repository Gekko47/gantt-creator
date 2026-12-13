using GanttCreator.Core.Operations;
using GanttCreator.Core.Scene;
using SkiaSharp;

namespace GanttCreator.Raster;

/// <summary>
/// The outcome of one bounded <see cref="RasterRenderSession.RenderNext"/> call.
/// </summary>
/// <param name="Complete">
/// <see langword="true"/> when this call finished the scene and
/// <paramref name="Result"/> carries the owned pixel result; otherwise
/// <see langword="false"/> and more chunks remain.
/// </param>
/// <param name="Result">
/// The owned pixel result on the final chunk, transferred to the caller exactly
/// once; null on every earlier chunk.
/// </param>
/// <param name="PrimitivesDrawn">The number of primitives this call painted.</param>
public readonly record struct RenderChunkResult(
    bool Complete,
    RasterRenderResult? Result,
    int PrimitivesDrawn);

/// <summary>
/// A resumable raster render: one canvas, one resolved font set, and one
/// primitive cursor, advanced in caller-sized chunks under an optional
/// <see cref="OperationBudget"/> (R9.1).
/// </summary>
/// <remarks>
/// <para>
/// The session performs the same validation and pinned-font resolution
/// <see cref="SceneRasterRenderer.Render"/> performed before R9.1, so a font
/// refusal still throws before any pixel is drawn. The canvas is cleared and
/// clipped once, in the constructor, and every chunk paints the scene's
/// primitives in the scene's own order. Chunk size therefore cannot change the
/// pixels; the chunk-size determinism test pins that.
/// </para>
/// <para>
/// <b>Cancellation is cooperative.</b> <see cref="RenderNext"/> checks the
/// budget once per call, before drawing, and throws
/// <see cref="OperationAbortedException"/> on an abort decision. The session
/// itself does not hand out a half-finished render; the caller owns the session
/// through a <c>using</c>/<c>finally</c>, so no partial result escapes.
/// </para>
/// <para>
/// <b>Ownership transfers once.</b> The final chunk returns the owned
/// <see cref="RasterRenderResult"/>. A call after that completion is refused
/// with <see cref="InvalidOperationException"/>; disposing the session after
/// the transfer does not dispose the caller's result.
/// </para>
/// </remarks>
public sealed class RasterRenderSession : IDisposable
{
    /// <summary>The closed checkpoint name for each chunk's budget check.</summary>
    private const string _checkpointName = "raster.primitives";

    /// <summary>The chunk size <see cref="RenderAll"/> uses.</summary>
    private const int _renderAllChunkPrimitives = 64;

    private readonly GanttScene _scene;
    private readonly RasterTransform _transform;
    private readonly Dictionary<(string Family, bool Bold), PinnedFontResolution> _fonts;
    private readonly float _hatchPitchPx;
    private readonly float _hatchLinePx;

    private RasterRenderResult? _result;
    private SKCanvas? _canvas;
    private int _nextPrimitiveIndex;
    private bool _disposed;

    /// <summary>Creates a session and prepares the canvas without drawing a primitive.</summary>
    /// <param name="scene">The immutable, ordered scene to draw.</param>
    /// <param name="dimensions">The validated pixel dimensions of the canvas.</param>
    /// <param name="background">The explicit canvas background.</param>
    /// <param name="fontSource">
    /// The pinned-font resolver; null selects <see cref="PinnedFontSource.Default"/>.
    /// The parameter exists so a test can inject a failure without a host.
    /// </param>
    /// <param name="fallbackSource">
    /// The reported-substitution fallback resolver (ADR-0070 D3 amendment);
    /// null disables the fallback, so a pinned refusal aborts the render.
    /// Production passes <see cref="SystemFontFallbackSource.Default"/>.
    /// </param>
    /// <exception cref="ArgumentNullException">Thrown when an argument is null.</exception>
    /// <exception cref="ArgumentOutOfRangeException">
    /// Thrown when the scene bounds are not finite and positive or a pixel
    /// dimension is not positive.
    /// </exception>
    /// <exception cref="ArgumentException">
    /// Thrown when a text primitive carries no resolvable font family or no
    /// positive font size — a scene-contract fault, not an environment fault.
    /// </exception>
    /// <exception cref="PinnedFontException">
    /// Thrown before any pixel is drawn when a pinned face a text primitive
    /// needs is missing, unloadable, or fails its identity check.
    /// </exception>
    public RasterRenderSession(
        GanttScene scene,
        PixelDimensions dimensions,
        RasterBackground background,
        PinnedFontSource? fontSource = null,
        SystemFontFallbackSource? fallbackSource = null)
    {
        ArgumentNullException.ThrowIfNull(scene);
        ArgumentNullException.ThrowIfNull(background);

        _scene = scene;
        _transform = RasterTransform.Create(scene.ChartBounds, dimensions);

        // R8.3 D3: collect the text work first and resolve every face it needs
        // before the result (and therefore any pixel) exists.
        List<SceneText> textPrimitives = [];
        foreach (ScenePrimitive primitive in scene.Primitives)
        {
            if (primitive is SceneText text)
            {
                textPrimitives.Add(text);
            }
        }

        RasterDeterminism determinism = RasterDeterminism.Pinned;
        if (textPrimitives.Count > 0)
        {
            PinnedFontSource source = fontSource ?? PinnedFontSource.Default;
            _fonts = SceneRasterRenderer.ResolveFonts(textPrimitives, source, fallbackSource);
            determinism = RasterDeterminism.Pinned with
            {
                FontIdentity = SceneRasterRenderer.BuildFontIdentity(_fonts),
            };
        }
        else
        {
            _fonts = [];
        }

        (_hatchPitchPx, _hatchLinePx) = SceneRasterRenderer.ResolveHatchMetrics();

        _result = new RasterRenderResult(dimensions, determinism);
        try
        {
            _canvas = new SKCanvas(_result.Bitmap);
            SceneRasterRenderer.PrepareCanvas(_canvas, dimensions, background);
        }
        catch
        {
            _canvas?.Dispose();
            _canvas = null;
            _result.Dispose();
            _result = null;
            throw;
        }
    }

    /// <summary>Gets a value indicating whether the final chunk has been returned.</summary>
    public bool IsComplete { get; private set; }

    /// <summary>Gets the number of primitives painted across every chunk so far.</summary>
    public int RenderedPrimitiveCount { get; private set; }

    /// <summary>
    /// Paints at most <paramref name="maxPrimitives"/> primitives in scene order,
    /// after one budget checkpoint.
    /// </summary>
    /// <param name="maxPrimitives">The maximum number of primitives to paint; must be positive.</param>
    /// <param name="budget">The optional cancellation/deadline budget.</param>
    /// <returns>
    /// The chunk outcome; the final chunk carries the owned result exactly once.
    /// </returns>
    /// <exception cref="ArgumentOutOfRangeException">
    /// <paramref name="maxPrimitives"/> is not positive.
    /// </exception>
    /// <exception cref="InvalidOperationException">The final chunk was already returned.</exception>
    /// <exception cref="ObjectDisposedException">The session has been disposed.</exception>
    /// <exception cref="OperationAbortedException">
    /// The budget's checkpoint refused the call; nothing was painted for this chunk.
    /// </exception>
    public RenderChunkResult RenderNext(int maxPrimitives, OperationBudget? budget = null)
    {
        ObjectDisposedException.ThrowIf(_disposed, this);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(maxPrimitives);
        if (IsComplete)
        {
            throw new InvalidOperationException(
                "The render session has already returned its result; a session renders once.");
        }

        if (budget is not null)
        {
            OperationCheckpointResult checkpoint = budget.Checkpoint(_checkpointName);
            if (checkpoint.ShouldAbort)
            {
                throw new OperationAbortedException(checkpoint);
            }
        }

        int remaining = _scene.Primitives.Count - _nextPrimitiveIndex;
        int count = Math.Min(maxPrimitives, remaining);
        for (int index = 0; index < count; index++)
        {
            ScenePrimitive primitive = _scene.Primitives[_nextPrimitiveIndex];
            SceneRasterRenderer.DrawPrimitive(
                _canvas!,
                _transform,
                primitive,
                _hatchPitchPx,
                _hatchLinePx,
                _fonts);
            _nextPrimitiveIndex++;
        }

        RenderedPrimitiveCount += count;

        if (_nextPrimitiveIndex >= _scene.Primitives.Count)
        {
            _canvas!.Dispose();
            _canvas = null;
            IsComplete = true;

            // Ownership transfers to the caller exactly once.
            RasterRenderResult result = _result!;
            _result = null;
            return new RenderChunkResult(true, result, count);
        }

        return new RenderChunkResult(false, null, count);
    }

    /// <summary>
    /// Renders the remaining primitives in chunks of 64 and returns the owned
    /// result.
    /// </summary>
    /// <param name="budget">The optional cancellation/deadline budget.</param>
    /// <returns>The owned pixel result; dispose it when done.</returns>
    /// <exception cref="OperationAbortedException">A chunk checkpoint aborted the render.</exception>
    /// <exception cref="ObjectDisposedException">The session has been disposed.</exception>
    /// <exception cref="InvalidOperationException">The final chunk was already returned.</exception>
    public RasterRenderResult RenderAll(OperationBudget? budget = null)
    {
        RenderChunkResult chunk;
        do
        {
            chunk = RenderNext(_renderAllChunkPrimitives, budget);
        }
        while (!chunk.Complete);

        return chunk.Result!;
    }

    /// <inheritdoc />
    public void Dispose()
    {
        Dispose(true);
        GC.SuppressFinalize(this);
    }

    private void Dispose(bool disposing)
    {
        if (_disposed)
        {
            return;
        }

        _disposed = true;
        if (disposing)
        {
            _canvas?.Dispose();
            _canvas = null;
            _result?.Dispose();
            _result = null;
        }
    }
}
