using GanttCreator.Core;
using SkiaSharp;

namespace GanttCreator.Raster;

/// <summary>
/// Draws a procurement hatch over a shape's area (R8.3 D8): explicit diagonal
/// lines clipped to the shape, at a pitch and stroke width already expressed in
/// device pixels.
/// </summary>
/// <remarks>
/// <para>
/// The host's <c>MsoPatternType</c> is a fixed device-pixel tile, so the plot's
/// hatch does not scale with the export DPI. The caller converts the catalogue's
/// <c>HatchPitchPt</c>/<c>HatchLinePt</c> tokens at the 96-dpi baseline (and
/// floors the line at one pixel) so a PNG shown beside the chart carries the
/// same hatch density and line weight (R8.3 R2, owner ruling 2026-11-28).
/// </para>
/// <para>
/// The Step-0 probe measured <c>SKPathEffect.Create2DLine</c> as
/// matrix-convention dependent (contradictory output across variants), so this
/// painter draws the lines itself: fully deterministic, every pixel accounted
/// for, cost bounded by the shape area divided by the pitch. Lines run at 45
/// degrees; the perpendicular pitch is the token, and the x-intercept step is
/// that pitch times the square root of two.
/// </para>
/// </remarks>
internal static class HatchPatternPainter
{
    private const float _diagonalFactor = 1.41421356f;

    /// <summary>Paints a hatch clipped to a shape's area.</summary>
    /// <param name="canvas">The canvas to paint into.</param>
    /// <param name="bounds">The shape's mapped pixel bounds.</param>
    /// <param name="clipPath">The shape path for a non-rectangular clip, or null for a rectangle.</param>
    /// <param name="pattern">The resolved hatch pattern; <see cref="GanttHatchPattern.None"/> paints nothing.</param>
    /// <param name="colour">The hatch line colour — the resolved style's fill colour (ADR-0077).</param>
    /// <param name="pitchPx">The perpendicular hatch pitch in device pixels.</param>
    /// <param name="lineWidthPx">The hatch line stroke width in device pixels.</param>
    public static void Paint(
        SKCanvas canvas,
        SKRect bounds,
        SKPath? clipPath,
        GanttHatchPattern pattern,
        SKColor colour,
        float pitchPx,
        float lineWidthPx)
    {
        if (pattern == GanttHatchPattern.None || bounds.Width <= 0 || bounds.Height <= 0)
        {
            return;
        }

        float step = pitchPx * _diagonalFactor;

        using SKPathBuilder builder = new();
        if (pattern is GanttHatchPattern.ForwardDiagonal or GanttHatchPattern.Cross)
        {
            AddDiagonal(builder, bounds, step, forward: true);
        }

        if (pattern is GanttHatchPattern.BackwardDiagonal or GanttHatchPattern.Cross)
        {
            AddDiagonal(builder, bounds, step, forward: false);
        }

        using SKPath path = builder.Detach();
        using SKPaint paint = new()
        {
            Style = SKPaintStyle.Stroke,
            IsAntialias = true,
            Color = colour,
            StrokeWidth = lineWidthPx,
            StrokeCap = SKStrokeCap.Butt,
        };

        _ = canvas.Save();
        if (clipPath is null)
        {
            canvas.ClipRect(bounds);
        }
        else
        {
            canvas.ClipPath(clipPath);
        }

        canvas.DrawPath(path, paint);
        canvas.Restore();
    }

    private static void AddDiagonal(SKPathBuilder builder, SKRect bounds, float step, bool forward)
    {
        if (forward)
        {
            // x - y = c: top-left to bottom-right.
            for (float offset = bounds.Left - bounds.Height; offset <= bounds.Right + bounds.Height; offset += step)
            {
                builder.MoveTo(offset, bounds.Top);
                builder.LineTo(offset + bounds.Height, bounds.Bottom);
            }
        }
        else
        {
            // x + y = c: bottom-left to top-right.
            for (float offset = bounds.Left; offset <= bounds.Right + bounds.Height; offset += step)
            {
                builder.MoveTo(offset, bounds.Top);
                builder.LineTo(offset - bounds.Height, bounds.Bottom);
            }
        }
    }
}
