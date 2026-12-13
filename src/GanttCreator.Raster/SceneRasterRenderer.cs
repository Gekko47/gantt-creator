using System.Globalization;
using System.Text;
using GanttCreator.Core;
using GanttCreator.Core.Scene;
using SkiaSharp;

namespace GanttCreator.Raster;

/// <summary>
/// Draws the immutable Gantt scene's rectangles, lines, polygons, and text
/// onto a CPU raster surface in the scene's own z-order.
/// </summary>
/// <remarks>
/// <para>
/// This is the R8.2/R8.3 renderer: a pure consumer of
/// <see cref="GanttScene.Primitives"/>. It never re-derives dates, lanes,
/// colours, widths, order, text bounds, or a label side (D1/D2); the single
/// points-to-pixels mapping in <see cref="RasterTransform"/> is the only
/// arithmetic it performs, and the canvas clip is the mapped scene bounds (D3).
/// </para>
/// <para>
/// Text draws with the pinned Aptos faces resolved through
/// <see cref="PinnedFontSource"/> (ADR-0070 D3). A text-bearing scene resolves
/// every face it uses <em>before any pixel is drawn</em>: a missing or
/// mismatched face aborts with a <see cref="PinnedFontException"/> and no
/// partial result escapes. A text-free scene never touches the font, which
/// keeps every primitive, hatch, and dash render host-free.
/// </para>
/// <para>
/// A text primitive whose style resolves no <see cref="SceneStyle.TextColour"/>
/// paints nothing: the renderer never chooses a colour, the scene-first rule's
/// analogue of the null fill/stroke mapping. A group carries identity but no
/// geometry and is skipped.
/// </para>
/// <para>
/// Hatch and stroke dash are R8.3's mapping obligations and are drawn here:
/// <see cref="HatchPatternPainter"/> clips the catalogue's diagonal families to
/// the shape at the <c>HatchPitchPt</c>/<c>HatchLinePt</c> tokens, and
/// <see cref="StrokeDashMap"/> supplies the closed dash table every stroke path
/// wears. A stroked primitive whose scene resolved no width draws at the
/// one-pixel raster hairline, the minimum visible stroke; a resolved width is
/// never replaced.
/// </para>
/// </remarks>
public static class SceneRasterRenderer
{
    /// <summary>
    /// The pixels-per-point scale the host draws a device-pixel pattern tile at
    /// (96 dpi). The hatch tokens are converted at this baseline rather than at
    /// the export scale, because the host's <c>MsoPatternType</c> tile does not
    /// grow with DPI (R8.3 R2).
    /// </summary>
    private const double _baselinePixelsPerPoint = 96.0 / 72.0;

    /// <summary>Renders a scene onto a new CPU raster surface.</summary>
    /// <param name="scene">The immutable, ordered scene to draw.</param>
    /// <param name="dimensions">The validated pixel dimensions of the canvas.</param>
    /// <param name="background">The explicit canvas background.</param>
    /// <param name="fontSource">
    /// The pinned-font resolver; null selects
    /// <see cref="PinnedFontSource.Default"/>. The parameter exists so a test
    /// can inject a failure without a host, and is otherwise not needed.
    /// </param>
    /// <param name="fallbackSource">
    /// The reported-substitution fallback resolver (ADR-0070 D3 amendment);
    /// null disables the fallback, so a pinned refusal aborts the render.
    /// Production passes <see cref="SystemFontFallbackSource.Default"/>.
    /// </param>
    /// <returns>The owned pixel result; dispose it when done.</returns>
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
    public static RasterRenderResult Render(
        GanttScene scene,
        PixelDimensions dimensions,
        RasterBackground background,
        PinnedFontSource? fontSource = null,
        SystemFontFallbackSource? fallbackSource = null)
    {
        using RasterRenderSession session = new(scene, dimensions, background, fontSource, fallbackSource);
        return session.RenderAll();
    }

    /// <summary>
    /// Draws one scene primitive onto <paramref name="canvas"/> in the scene's
    /// contract order.
    /// </summary>
    /// <remarks>
    /// <see cref="RasterRenderSession"/> calls this once per primitive, so a
    /// chunk boundary can never change the paint order or the canvas state.
    /// </remarks>
    /// <param name="canvas">The canvas created and clipped for the session.</param>
    /// <param name="transform">The session's points-to-pixels mapping.</param>
    /// <param name="primitive">The primitive to paint.</param>
    /// <param name="hatchPitchPx">The catalogue hatch pitch in device pixels.</param>
    /// <param name="hatchLinePx">The catalogue hatch line width in device pixels.</param>
    /// <param name="fonts">The session's resolved pinned faces.</param>
    internal static void DrawPrimitive(
        SKCanvas canvas,
        RasterTransform transform,
        ScenePrimitive primitive,
        float hatchPitchPx,
        float hatchLinePx,
        Dictionary<(string Family, bool Bold), PinnedFontResolution> fonts)
    {
        switch (primitive)
        {
            case SceneRect rect:
                DrawRect(canvas, transform, rect, hatchPitchPx, hatchLinePx);
                break;
            case SceneLine line:
                DrawLine(canvas, transform, line);
                break;
            case ScenePolygon polygon:
                DrawPolygon(canvas, transform, polygon, hatchPitchPx, hatchLinePx);
                break;
            case SceneText text:
                DrawText(canvas, transform, text, fonts);
                break;
            case SceneGroup:
                // A group carries identity but no geometry.
                break;
            default:
                // The scene's primitive set is closed; an unknown kind paints
                // nothing rather than being guessed at.
                break;
        }
    }

    /// <summary>
    /// Clears the canvas with the explicit background and clips it to the mapped
    /// scene bounds.
    /// </summary>
    /// <param name="canvas">The canvas created for the session.</param>
    /// <param name="dimensions">The validated pixel dimensions of the canvas.</param>
    /// <param name="background">The explicit canvas background.</param>
    internal static void PrepareCanvas(
        SKCanvas canvas,
        PixelDimensions dimensions,
        RasterBackground background)
    {
        SKColor clearColour = background.Fill is { } fill
            ? ToSkColor(fill)
            : SKColors.Transparent;
        canvas.Clear(clearColour);

        // The canvas is exactly the mapped scene bounds, so the clip is stated
        // once here rather than per primitive (D3).
        canvas.ClipRect(new SKRect(0, 0, dimensions.PixelWidth, dimensions.PixelHeight));
    }

    /// <summary>
    /// Resolves the catalogue's hatch pitch and line width to device pixels at
    /// the fixed 96-dpi baseline.
    /// </summary>
    /// <returns>The hatch pitch and the floored hatch line width, in pixels.</returns>
    internal static (float HatchPitchPx, float HatchLinePx) ResolveHatchMetrics()
    {
        // The hatch pitch and stroke width are chart metrics, not per-entity
        // scene values (ADR-0007 D7), so they are read from the code-owned
        // catalogue once per render.
        //
        // They are converted to device pixels at the 96-dpi baseline, not
        // through the export transform: the host's pattern tile is a fixed
        // bitmap, so a hatch that scaled with the export DPI would come out
        // several times coarser than the plot (the live 2026-11-28 report).
        // The line is floored at one pixel because the host's tile draws a
        // one-pixel line whatever the token says.
        float hatchPitchPx =
            (float)(GanttCatalogues.MetricDefault("HatchPitchPt") * _baselinePixelsPerPoint);
        float hatchLinePx = Math.Max(
            1f,
            (float)(GanttCatalogues.MetricDefault("HatchLinePt") * _baselinePixelsPerPoint));
        return (hatchPitchPx, hatchLinePx);
    }

    internal static Dictionary<(string Family, bool Bold), PinnedFontResolution> ResolveFonts(
        List<SceneText> textPrimitives,
        PinnedFontSource source,
        SystemFontFallbackSource? fallback = null)
    {
        Dictionary<(string Family, bool Bold), PinnedFontResolution> fonts = [];
        foreach (SceneText text in textPrimitives)
        {
            string? family = text.Style.FontFamily;
            if (string.IsNullOrWhiteSpace(family))
            {
                throw new PinnedFontException(
                    PinnedFontRefusal.FamilyMismatch,
                    fontFamily: string.Empty,
                    observed: null);
            }

            if (text.Style.FontSizePt is not { } size || size <= 0)
            {
                throw new ArgumentException(
                    $"The text primitive '{text.PrimitiveId}' carries no positive font size; the raster renderer cannot draw it.",
                    nameof(textPrimitives));
            }

            (string Family, bool Bold) key = (family, text.Style.Bold == true);
            if (!fonts.ContainsKey(key))
            {
                PinnedFontResolution resolution = source.Resolve(family, key.Bold);
                if (!resolution.Succeeded)
                {
                    // ADR-0070 D3 amendment (2026-12-13): with a fallback source
                    // supplied, a pinned refusal draws with the fallback face
                    // instead of aborting; the export gate reports the
                    // substitution and the determinism identity records the
                    // fallback face actually drawn. Without one, the typed
                    // refusal stands exactly as before.
                    PinnedFontResolution? fallbackResolution = fallback?.Resolve(key.Bold);
                    if (fallbackResolution is { Succeeded: true })
                    {
                        fonts[key] = fallbackResolution;
                        continue;
                    }

                    throw new PinnedFontException(
                        resolution.Refusal!.Value,
                        family,
                        resolution.Observed,
                        resolution.SearchedPaths);
                }

                fonts[key] = resolution;
            }
        }

        return fonts;
    }

    internal static string BuildFontIdentity(
        Dictionary<(string Family, bool Bold), PinnedFontResolution> fonts)
    {
        StringBuilder builder = new();
        foreach (PinnedFontFace face in PinnedFontSet.Faces)
        {
            if (!fonts.TryGetValue((face.Family, face.IsBold), out PinnedFontResolution? resolution)
                || resolution.Observed is not { } observed)
            {
                continue;
            }

            if (builder.Length > 0)
            {
                _ = builder.Append("; ");
            }

            _ = builder.Append(observed.PostScriptName)
                .Append(' ')
                .Append(observed.NameTableVersion)
                .Append(" upem=")
                .Append(observed.UnitsPerEm.ToString(CultureInfo.InvariantCulture));
        }

        // Fallback faces (ADR-0070 D3 amendment) are recorded too, so the
        // determinism identity always names the face actually drawn.
        foreach (KeyValuePair<(string Family, bool Bold), PinnedFontResolution> entry in fonts
                     .OrderBy(static pair => pair.Key.Family, StringComparer.Ordinal)
                     .ThenBy(static pair => pair.Key.Bold))
        {
            bool isPinned = PinnedFontSet.Faces.Any(face =>
                face.IsBold == entry.Key.Bold
                && string.Equals(face.Family, entry.Key.Family, StringComparison.Ordinal));
            if (isPinned || entry.Value.Observed is not { } observed)
            {
                continue;
            }

            if (builder.Length > 0)
            {
                _ = builder.Append("; ");
            }

            _ = builder.Append(observed.PostScriptName)
                .Append(' ')
                .Append(observed.NameTableVersion)
                .Append(" upem=")
                .Append(observed.UnitsPerEm.ToString(CultureInfo.InvariantCulture));
        }

        return builder.Length > 0 ? builder.ToString() : "none";
    }

    private static void DrawRect(
        SKCanvas canvas,
        RasterTransform transform,
        SceneRect rect,
        float hatchPitchPx,
        float hatchLinePx)
    {
        SKRect bounds = ToSkRect(transform, rect.Bounds);

        // A hatched shape draws its background (the scene's pattern background) and
        // then the hatch lines in its fill colour (ADR-0077). A solid shape keeps its
        // fill as a single swatch.
        bool hatched = rect.Style.HatchPattern != GanttHatchPattern.None;
        if (hatched)
        {
            if (rect.Style.HatchBackgroundColour is { } background)
            {
                using SKPaint backdrop = CreateFillPaint(background);
                canvas.DrawRect(bounds, backdrop);
            }

            if (rect.Style.FillColour is { } hatchColour)
            {
                HatchPatternPainter.Paint(
                    canvas,
                    bounds,
                    null,
                    rect.Style.HatchPattern,
                    ToSkColor(hatchColour),
                    hatchPitchPx,
                    hatchLinePx);
            }
        }
        else if (rect.Style.FillColour is { } fill)
        {
            using SKPaint paint = CreateFillPaint(fill);
            canvas.DrawRect(bounds, paint);
        }

        if (rect.Style.StrokeColour is { } stroke)
        {
            float widthPx = ResolveStrokeWidth(rect.Style.OutlineWidthPt, transform);
            using SKPathEffect? dash = StrokeDashMap.Create(rect.Style.StrokeDash, widthPx);
            using SKPaint paint = CreateStrokePaint(stroke, widthPx, dash, rect.Style.StrokeDash);
            canvas.DrawRect(bounds, paint);
        }
    }

    private static void DrawLine(SKCanvas canvas, RasterTransform transform, SceneLine line)
    {
        if (line.Style.StrokeColour is not { } stroke)
        {
            return;
        }

        float widthPx = ResolveStrokeWidth(line.Style.OutlineWidthPt, transform);
        using SKPathEffect? dash = StrokeDashMap.Create(line.Style.StrokeDash, widthPx);
        using SKPaint paint = CreateStrokePaint(stroke, widthPx, dash, line.Style.StrokeDash);
        canvas.DrawLine(
            transform.X(line.From.X),
            transform.Y(line.From.Y),
            transform.X(line.To.X),
            transform.Y(line.To.Y),
            paint);
    }

    private static void DrawPolygon(
        SKCanvas canvas,
        RasterTransform transform,
        ScenePolygon polygon,
        float hatchPitchPx,
        float hatchLinePx)
    {
        bool hasFill = polygon.Style.FillColour is not null;
        bool hasStroke = polygon.Style.StrokeColour is not null;
        if (!hasFill && !hasStroke)
        {
            return;
        }

        SKPoint[] points = new SKPoint[polygon.Points.Count];
        for (int index = 0; index < points.Length; index++)
        {
            points[index] = new SKPoint(
                transform.X(polygon.Points[index].X),
                transform.Y(polygon.Points[index].Y));
        }

        using SKPathBuilder builder = new();
        builder.AddPoly(points, close: true);
        using SKPath path = builder.Detach();

        // Same rule as DrawRect: a hatched polygon draws the scene background, then
        // the hatch lines in its fill colour; a solid polygon keeps its fill.
        bool hatched = polygon.Style.HatchPattern != GanttHatchPattern.None;
        if (hatched)
        {
            if (polygon.Style.HatchBackgroundColour is { } background)
            {
                using SKPaint backdrop = CreateFillPaint(background);
                canvas.DrawPath(path, backdrop);
            }

            if (polygon.Style.FillColour is { } hatchColour)
            {
                HatchPatternPainter.Paint(
                    canvas,
                    path.Bounds,
                    path,
                    polygon.Style.HatchPattern,
                    ToSkColor(hatchColour),
                    hatchPitchPx,
                    hatchLinePx);
            }
        }
        else if (polygon.Style.FillColour is { } fill)
        {
            using SKPaint paint = CreateFillPaint(fill);
            canvas.DrawPath(path, paint);
        }

        if (polygon.Style.StrokeColour is { } stroke)
        {
            float widthPx = ResolveStrokeWidth(polygon.Style.OutlineWidthPt, transform);
            using SKPathEffect? dash = StrokeDashMap.Create(polygon.Style.StrokeDash, widthPx);
            using SKPaint paint = CreateStrokePaint(stroke, widthPx, dash, polygon.Style.StrokeDash);
            canvas.DrawPath(path, paint);
        }
    }

    private static void DrawText(
        SKCanvas canvas,
        RasterTransform transform,
        SceneText text,
        Dictionary<(string Family, bool Bold), PinnedFontResolution> fonts)
    {
        if (text.Style.TextColour is not { } colour)
        {
            // R8.3 D6: the scene resolved no text colour. The renderer never
            // chooses one, so there is nothing to paint.
            return;
        }

        SKRect bounds = ToSkRect(transform, text.TextBounds);
        PinnedFontResolution resolution = fonts[(text.Style.FontFamily!, text.Style.Bold == true)];
        float sizePx = transform.Length(text.Style.FontSizePt!.Value);

        SKFont font = CreateFont(resolution.Typeface!, sizePx);
        try
        {
            SKFontMetrics metrics = font.Metrics;
            float baseline = ((bounds.Top + bounds.Bottom) / 2f) - ((metrics.Ascent + metrics.Descent) / 2f);
            SKTextAlign alignment = MapAlignment(text.Alignment);
            float inset = text.LeftInsetPt > 0 ? transform.Length(text.LeftInsetPt) : 0f;
            float x = alignment == SKTextAlign.Left
                ? bounds.Left + inset
                : alignment == SKTextAlign.Center
                    ? bounds.MidX
                    : bounds.Right;

            using SKPaint paint = new() { IsAntialias = true, Color = ToSkColor(colour) };

            // The host clips a label's text to its textbox; the raster renderer
            // does the same so a glyph can never spill past the resolved box.
            _ = canvas.Save();
            canvas.ClipRect(bounds);
            canvas.DrawText(text.Text, x, baseline, alignment, font, paint);
            canvas.Restore();
        }
        finally
        {
            font.Dispose();
        }
    }

    private static SKFont CreateFont(SKTypeface typeface, float sizePx) => new(typeface, sizePx, 1f, 0f);

    private static SKTextAlign MapAlignment(GanttTextAlignment alignment) => alignment switch
    {
        GanttTextAlignment.Left => SKTextAlign.Left,
        GanttTextAlignment.Centre => SKTextAlign.Center,
        GanttTextAlignment.Right => SKTextAlign.Right,
        _ => throw new ArgumentOutOfRangeException(
            nameof(alignment),
            alignment,
            "No SkiaSharp text alignment maps this value."),
    };

    private static SKRect ToSkRect(RasterTransform transform, RectD bounds) => new(
        transform.X(bounds.Left),
        transform.Y(bounds.Top),
        transform.X(bounds.Right),
        transform.Y(bounds.Bottom));

    private static SKPaint CreateFillPaint(ColourHex fill) => new()
    {
        Style = SKPaintStyle.Fill,
        IsAntialias = true,
        Color = ToSkColor(fill),
    };

    private static SKPaint CreateStrokePaint(
        ColourHex stroke,
        float widthPx,
        SKPathEffect? dashEffect,
        GanttStrokeDash dash) => new()
        {
            Style = SKPaintStyle.Stroke,
            IsAntialias = true,
            Color = ToSkColor(stroke),
            StrokeWidth = widthPx,
            StrokeCap = StrokeDashMap.CapFor(dash),
            StrokeJoin = SKStrokeJoin.Miter,
            PathEffect = dashEffect,
        };

    private static float ResolveStrokeWidth(double? widthPt, RasterTransform transform) =>
        widthPt is { } width && width > 0 ? transform.Length(width) : 1f;

    private static SKColor ToSkColor(ColourHex colour) => new(
        (byte)(colour.ARGB >> 16),
        (byte)(colour.ARGB >> 8),
        (byte)colour.ARGB,
        (byte)(colour.ARGB >> 24));
}
