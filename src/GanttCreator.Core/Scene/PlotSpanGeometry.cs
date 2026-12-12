namespace GanttCreator.Core.Scene;

/// <summary>
/// Live-anchoring arithmetic for the plot-spanning shapes (ADR-0037 D1).
/// </summary>
public static class PlotSpanGeometry
{
    /// <summary>
    /// Lifts a plot rectangle's top edge <paramref name="overlapPt"/> into the header
    /// row and grows its height by the same amount, leaving its bottom unchanged.
    /// </summary>
    /// <param name="plot">The plot rectangle as measured.</param>
    /// <param name="overlapPt">The sub-row overlap, from the catalogue token.</param>
    /// <returns>The adjusted rectangle; unchanged when the overlap is zero.</returns>
    /// <remarks>
    /// <para>
    /// <b>Why the top edge moves up and not the bottom edge down.</b> The bottom is
    /// the plot's own boundary and several entity contracts are stated against it; the
    /// top is the only edge with no such meaning, so it is the only one that can absorb
    /// the overlap without moving anything the product has an opinion about.
    /// </para>
    /// <para>
    /// <b>Why not the row above.</b> A whole-row overlap would work too, but it would
    /// paint over whatever the user replaced that row with. Half a point is enough to
    /// resolve the shape's cell anchor to the header and cannot reach visibly.
    /// </para>
    /// </remarks>
    public static RectD LiftTopIntoHeader(RectD plot, double overlapPt)
    {
        ArgumentOutOfRangeException.ThrowIfNegative(overlapPt);
        return overlapPt == 0
            ? plot
            : new RectD(plot.X, plot.Y - overlapPt, plot.Width, plot.Height + overlapPt);
    }

    /// <summary>
    /// Extends a plot rectangle's bottom edge down through the reserved anchor row and
    /// half the closing line, growing its height and leaving its top unchanged
    /// (ADR-0038 D2).
    /// </summary>
    /// <param name="plot">The plot rectangle as measured.</param>
    /// <param name="anchorRowHeightPt">
    /// The reserved anchor row's measured height, from the <c>ChartAnchorRowHeightPt</c>
    /// token. Zero reproduces the pre-ADR-0038 geometry exactly.
    /// </param>
    /// <param name="majorBoundaryPt">The closing line's width, from <c>MajorBoundaryPt</c>.</param>
    /// <returns>The adjusted rectangle.</returns>
    /// <remarks>
    /// <para>
    /// <b>This is NOT the mirror of <see cref="LiftTopIntoHeader"/>, and must not be
    /// written as one.</b> Excel resizes a shape on a row insert only when the
    /// insertion point is strictly below the relevant cell anchor, and the two ends
    /// behave differently: an insert at a shape's <c>TopLeftCell</c> row SLIDES it
    /// (<c>TopDelta</c> +18, <c>HeightDelta</c> 0), while an insert at its
    /// <c>BottomRightCell</c> row STRETCHES it (<c>HeightDelta</c> +18). Measured
    /// 2026-10-03, <c>scripts/probe-anchor-row-height.ps1</c> and
    /// <c>scripts/probe-frame-stretch.ps1</c>.
    /// </para>
    /// <para>
    /// <b>Why the top could be an overlap and the bottom must be a row.</b> Every
    /// insert the add-in performs targets one row past the body, so the bottom edge
    /// needs a cell anchor strictly BELOW that point, and only a reserved row can
    /// create one -- lifting the edge alone cannot. That is the asymmetry this method
    /// exists to encode, and the reason a "symmetrise the two edges" cleanup re-breaks
    /// the bottom.
    /// </para>
    /// <para>
    /// <b>Why half the line is included in the extension.</b> The closing line
    /// (D3) is centred on the boundary with width <paramref name="majorBoundaryPt"/>,
    /// so it covers <c>boundary - w/2 .. boundary + w/2</c>. The bands must reach that
    /// boundary -- and stop there -- so the extension is the anchor row plus half a
    /// line. At the defaults that is 0.25 + 0.5 = <b>0.75pt</b>, the line covers
    /// <c>plotBottom + 0.25 .. plotBottom + 1.25</c>, and the band bottom lands on
    /// <c>plotBottom + 0.75</c>: covered, with nothing spare.
    /// </para>
    /// </remarks>
    public static RectD ExtendBottomIntoAnchorRow(
        RectD plot,
        double anchorRowHeightPt,
        double majorBoundaryPt)
    {
        ArgumentOutOfRangeException.ThrowIfNegative(anchorRowHeightPt);
        ArgumentOutOfRangeException.ThrowIfNegative(majorBoundaryPt);

        double extensionPt = BottomExtensionPt(anchorRowHeightPt, majorBoundaryPt);
        return extensionPt == 0
            ? plot
            : new RectD(plot.X, plot.Y, plot.Width, plot.Height + extensionPt);
    }

    /// <summary>
    /// Whether this composition has an anchor row, and therefore an overhang and a
    /// closing line at all (ADR-0038 D1).
    /// </summary>
    /// <param name="anchorRowHeightPt">The reserved anchor row's measured height.</param>
    /// <returns><see langword="true"/> when the plot bottom is extended.</returns>
    /// <remarks>
    /// <para>
    /// <b>Why this is a predicate and not merely an arithmetic outcome.</b> The
    /// extension is <c>anchor + w/2</c>, so with an anchor row of <b>zero</b> it would
    /// still be half a line -- 0.5pt -- and the token's "zero restores the previous
    /// geometry exactly" claim would be false by half a point. The closing line exists
    /// only to terminate stacks that overhang into the anchor row; with no anchor row
    /// there is nothing to overhang and nothing to terminate, so the whole mechanism
    /// switches off rather than leaving half of itself applied.
    /// </para>
    /// <para>
    /// The alternative -- treating half a line as a legitimate zero-anchor extension --
    /// would make the retunable claim untrue and leave a closing line drawn across the
    /// plot's own bottom edge with no band under it.
    /// </para>
    /// </remarks>
    public static bool HasAnchorRow(double anchorRowHeightPt)
    {
        ArgumentOutOfRangeException.ThrowIfNegative(anchorRowHeightPt);
        return anchorRowHeightPt > 0;
    }

    /// <summary>
    /// The Y coordinate of the closing line: the plot's bottom edge plus the anchor
    /// row and half the line (ADR-0038 D3).
    /// </summary>
    /// <param name="plotBottomPt">The plot's own bottom edge.</param>
    /// <param name="anchorRowHeightPt">The reserved anchor row's measured height.</param>
    /// <param name="majorBoundaryPt">The closing line's width.</param>
    /// <returns>The closing line's centre Y.</returns>
    /// <remarks>
    /// <para>
    /// <b>The same arithmetic as the extension, read once.</b> The line's centre must
    /// equal the bands' bottom or the overhang is either uncovered or painted past the
    /// line, and two independent expressions of "plotBottom + anchor + w/2" are two
    /// chances to disagree. The extension and this coordinate therefore both call
    /// <see cref="BottomExtensionPt"/>.
    /// </para>
    /// <para>
    /// <b>Coverage is arithmetic, never measurement.</b> An Excel <c>AddLine</c> has a
    /// degenerate bounding box -- its <c>Top + Height</c> is a point, not the stroke --
    /// so a test that measures whether the band is "covered" by reading the line's
    /// bounds reports <c>False</c> for a correctly drawn chart. Coverage comes from
    /// <c>Line.Weight</c>, which is why the assertion is this subtraction.
    /// </para>
    /// </remarks>
    public static double ClosingLineBottomPt(
        double plotBottomPt,
        double anchorRowHeightPt,
        double majorBoundaryPt) =>
        plotBottomPt + BottomExtensionPt(anchorRowHeightPt, majorBoundaryPt);

    /// <summary>
    /// How far the plot-spanning shapes extend below the plot's bottom edge: the anchor
    /// row plus half the closing line.
    /// </summary>
    /// <param name="anchorRowHeightPt">The reserved anchor row's measured height.</param>
    /// <param name="majorBoundaryPt">The closing line's width.</param>
    /// <returns>The extension in points.</returns>
    /// <remarks>
    /// Private because both callers above are the contract. Publishing it would invite
    /// a fourth expression of the same sum to be written somewhere it can drift.
    /// </remarks>
    private static double BottomExtensionPt(double anchorRowHeightPt, double majorBoundaryPt) =>
        HasAnchorRow(anchorRowHeightPt) ? anchorRowHeightPt + (majorBoundaryPt / 2) : 0d;
}
