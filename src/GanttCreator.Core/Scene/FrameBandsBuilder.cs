using System.Globalization;

namespace GanttCreator.Core.Scene;

/// <summary>Builds chart-owned frame, header, band, title, and grid primitives.</summary>
public static class FrameBandsBuilder
{
    private const string _titleOverflowCode = "TitleOverflow";
    private const string _periodLabelsSuppressedCode = "AllPeriodLabelsSuppressed";

    /// <summary>The warning code raised when the frame had to be shortened at the top.</summary>
    private const string _frameClampedToSheetCode = "FrameClampedToSheet";

    /// <summary>Attempts to build the frame and time bands.</summary>
    /// <param name="request">The typed frame/band request.</param>
    /// <param name="textMeasurer">The injected deterministic text-width seam.</param>
    /// <returns>A typed result or refusal.</returns>
    public static FrameBandsCreationOutcome TryBuild(FrameBandsRequest? request, ITextWidthMeasurer? textMeasurer)
    {
        if (request is null)
        {
            return Refused(FrameBandsRefusal.NullRequest);
        }

        if (request.TimeScale is null)
        {
            return Refused(FrameBandsRefusal.InvalidTimeScale);
        }

        if (!GanttChartSettings.IsCompatible(request.Scale, request.PeriodLabelFormat))
        {
            return Refused(FrameBandsRefusal.IncompatibleSettings);
        }

        if (!ValidGeometry(request))
        {
            return Refused(FrameBandsRefusal.InvalidGeometry);
        }

        if (request.ShowTitle && string.IsNullOrWhiteSpace(request.ChartTitle))
        {
            return Refused(FrameBandsRefusal.BlankVisibleTitle);
        }

        if (textMeasurer is null)
        {
            return Refused(FrameBandsRefusal.TextMeasurementUnavailable);
        }

        if (request.Theme is null || !ValidTheme(request.Theme))
        {
            return Refused(FrameBandsRefusal.InvalidTheme);
        }

        if (request.ShowTitle && !textMeasurer.TryMeasure(request.ChartTitle, out _))
        {
            return Refused(FrameBandsRefusal.TextMeasurementUnavailable);
        }

        BandSequenceCreationOutcome sequenceOutcome = BandSequence.TryCreate(
            request.TimeScale,
            request.Scale,
            request.PeriodLabelFormat,
            request.PlotBounds,
            request.MinimumHeaderLabelWidthPt,
            textMeasurer,
            request.PeriodLabelReferencePlotWidthPt
        );
        if (sequenceOutcome.Sequence is not { } sequence)
        {
            return Refused(
                sequenceOutcome.Refusal == BandSequenceRefusal.IncompatibleSettings
                    ? FrameBandsRefusal.IncompatibleSettings
                    : FrameBandsRefusal.InvalidGeometry
            );
        }

        // Entity guide §5/§6: the YEAR band is the upper strip and the PERIOD band sits
        // BELOW it, immediately above the plot. Stacked upward from the plot's top
        // edge that is: period first, then year, then (for export only) the title.
        //
        // These were previously built the other way round - year directly above the
        // plot, period above that - so a live chart drew the year band over the
        // header row and pushed the period band onto the reserved title row. It was
        // invisible in the fixtures because the golden builds from Core with its own
        // band heights, and it only appeared once the bands were finally positioned
        // against real measured rows.
        RectD periodBounds = new(
            request.PlotBounds.X,
            request.PlotBounds.Y - request.PeriodBandHeightPt,
            request.PlotBounds.Width,
            request.PeriodBandHeightPt
        );
        RectD yearBounds = new(
            request.PlotBounds.X,
            periodBounds.Y - request.YearBandHeightPt,
            request.PlotBounds.Width,
            request.YearBandHeightPt
        );
        RectD contentBounds = Union(request.PanelBounds, yearBounds, periodBounds, request.PlotBounds);

        // Owner ruling 2026-11-19: the drawn title sits where the LIVE title sits — over the
        // data panel's columns, on the row the year band occupies — not as a full-width band
        // above every band. The live title is an owned textbox with exactly this box
        // (GanttRefreshOrchestrator), so the copy and the sheet read as one chart. A
        // composition with no panel falls back to the plot's own columns, which is the only
        // table-width field it has.
        RectD? titleBounds = request.ShowTitle
            ? new RectD(request.PanelBounds.Left, yearBounds.Y, request.PanelBounds.Width, yearBounds.Height)
            : null;
        RectD unionBounds = titleBounds is { } title ? Union(contentBounds, title) : contentBounds;
        // Each side is padded independently (ADR-0031 D1). A live chart's top and
        // bottom margins are whole measured rows while its left margin is zero, so
        // the plot sits flush against the data table instead of being pushed one
        // margin-width away from it. Export passes ChartPaddingPt.Uniform and is
        // unaffected.
        ChartPaddingPt padding = request.Padding;
        RectD rawChartBounds = new(
            unionBounds.X - padding.LeftPt,
            unionBounds.Y - padding.TopPt,
            unionBounds.Width + padding.LeftPt + padding.RightPt,
            unionBounds.Height + padding.TopPt + padding.BottomPt
        );

        // The live chart's coordinates are the sheet's own (ADR-0047), so the
        // CONTENT must be on the sheet: a band above row 1 cannot be drawn at
        // all, and Excel would silently clamp it - moving the band down over
        // the row it belongs to. A build that cannot be drawn where the model
        // says is refused, not misplaced.
        if (request.SheetCoordinates && unionBounds.Y < 0d)
        {
            return Refused(FrameBandsRefusal.ContentAboveSheet);
        }

        // The FRAME's own top margin may reach above the sheet, and is then
        // clamped. Excel clamps a shape whose top is negative to the top of the
        // sheet, and a clamped top with an unchanged height moves the BOTTOM
        // down: the frame would then end lower than the geometry says, and the
        // chart's background and right edge would sit below the row they
        // belong to. Clamping the top here and taking the difference off the
        // HEIGHT keeps the bottom exactly where it was - the frame shortens
        // towards its top instead of growing downwards - so what is drawn is
        // what the scene says.
        double topClampPt = request.SheetCoordinates ? Math.Max(0d, -rawChartBounds.Y) : 0d;
        RectD chartBounds = topClampPt > 0d
            ? new RectD(
                rawChartBounds.X,
                rawChartBounds.Y + topClampPt,
                rawChartBounds.Width,
                rawChartBounds.Height - topClampPt)
            : rawChartBounds;
        ChartFrameGeometry geometry = new(chartBounds, contentBounds, titleBounds, yearBounds, periodBounds);

        // ADR-0037 D1: the vertical extent every PLOT-SPANNING shape shares --
        // background, alternate bands, vertical grid lines.
        //
        // Its top is lifted PlotBandHeaderOverlapPt ABOVE the plot's own top edge,
        // into the header row, and its height grows by the same amount so the bottom
        // is unchanged. Excel resizes a shape on a row insert only when the insertion
        // point is strictly below the shape's TopLeftCell row; with the top exactly on
        // the header/body boundary, a row added at the TOP of the body left the shape
        // sliding instead of stretching (measured 2026-10-03,
        // scripts/probe-frame-stretch.ps1) and the plot stayed unpainted there. Half a
        // point resolves TopLeftCell to the HEADER row, so every body insert is now
        // strictly below the anchor. The header paints at ZLayer.Frame, over these, so
        // the overlap is invisible; and export, which has no rows to anchor to, is
        // unaffected because the geometry it reads is unchanged.
        //
        // Zero reproduces the previous behaviour exactly, so this is a retunable
        // mechanism rather than an irreversible one.
        RectD plotSpanBounds = PlotSpanGeometry.LiftTopIntoHeader(request.PlotBounds, request.PlotBandHeaderOverlapPt);

        // ADR-0038 D2: the vertical extent every PLOT-SPANNING shape shares --
        // background, alternate bands, vertical grid lines -- now also extends DOWN
        // through the reserved anchor row and half the closing line.
        //
        // The top is lifted (ADR-0037 D1) because a body insert at or above a shape's
        // TopLeftCell row makes Excel SLIDE it; the bottom is extended because every
        // insert the add-in performs targets one row past the body, so the bottom edge
        // needs a cell anchor strictly below that point or the same shape slides
        // instead of stretching. Measured 2026-10-03
        // (scripts/probe-anchor-row-height.ps1 Q2): an insert at the anchor row gives
        // HeightDelta = 18, a full body row.
        //
        // The two are NOT symmetric, and this is the asymmetry: the top is a sub-row
        // overlap into the header, the bottom is a reserved row of its own. "Symmetrising"
        // them -- mirroring one onto the other -- re-breaks the bottom, because no
        // overlap can create a row for an edge to anchor into.
        //
        // Zero reproduces the previous behaviour exactly, so this is retunable rather
        // than baked in.
        plotSpanBounds = PlotSpanGeometry.ExtendBottomIntoAnchorRow(
            plotSpanBounds,
            request.ChartAnchorRowHeightPt,
            request.MajorBoundaryPt);

        List<ScenePrimitive> primitives =
        [
            // The background stays chartBounds, NOT plotSpanBounds. It spans the whole
            // chart including the title and panel, so its top already sits above the
            // header row and every body insert is strictly below its anchor -- it needs
            // no overlap, and shrinking it to the plot would leave the headers unpainted.
            new SceneRect("chart:background", SceneOwnerId.Chart, ZLayer.Background, chartBounds, request.Theme.Background),
        ];
        List<SceneWarning> warnings = [];
        if (topClampPt > 0d)
        {
            warnings.Add(
                new SceneWarning(
                    SceneOwnerId.Chart,
                    _frameClampedToSheetCode,
                    "The chart frame started above the top of the sheet, so it was shortened at the top to keep its bottom edge where it belongs."));
        }

        AddBands(primitives, request, sequence, plotSpanBounds);
        AddHeaders(primitives, request, sequence, geometry);
        AddTitle(primitives, warnings, request, geometry, textMeasurer);
        AddGrid(primitives, request, plotSpanBounds);
        AddClosingLine(primitives, request);
        AddOuterFrame(primitives, request, chartBounds);
        if (sequence.Periods.Count > 0 && sequence.Periods.All(period => !period.ShowLabel))
        {
            warnings.Add(new SceneWarning(SceneOwnerId.Chart, _periodLabelsSuppressedCode, "All period labels were suppressed."));
        }

        return new FrameBandsCreationOutcome(new FrameBandsResult(geometry, primitives, warnings), null);
    }

    private static void AddBands(
        List<ScenePrimitive> primitives,
        FrameBandsRequest request,
        BandSequence sequence,
        RectD plotSpan)
    {
        if (!request.AlternateBanding)
        {
            return;
        }

        for (int index = 1; index < sequence.Periods.Count; index += 2)
        {
            BandInterval period = sequence.Periods[index];
            primitives.Add(
                new SceneRect(
                    $"chart:band:{index}",
                    SceneOwnerId.Chart,
                    ZLayer.AlternateBand,
                    new RectD(period.Left, plotSpan.Y, period.Width, plotSpan.Height),
                    request.Theme.AlternateBand
                )
            );
        }
    }

    /// <summary>
    /// Emits the year and period header bands, taking each band's VERTICAL extent
    /// from the already-resolved <see cref="ChartFrameGeometry"/>.
    /// </summary>
    /// <param name="primitives">The primitive list to append to.</param>
    /// <param name="request">The frame/band request.</param>
    /// <param name="sequence">The resolved band sequence.</param>
    /// <param name="geometry">
    /// The resolved geometry, whose <see cref="ChartFrameGeometry.YearBounds"/> and
    /// <see cref="ChartFrameGeometry.PeriodBounds"/> are the single authority for
    /// where each band sits.
    /// </param>
    /// <remarks>
    /// <para>
    /// This method previously recomputed both bands from
    /// <c>PlotBounds.Y</c> and the two band heights, and it computed them in the
    /// OPPOSITE order to <c>TryBuild</c>: it put the year band directly above the
    /// plot and the period band above that, while <c>TryBuild</c> puts the period
    /// band directly above the plot and the year band above it. So the
    /// <see cref="ChartFrameGeometry"/> this method's own caller returned described
    /// one arrangement and the primitives it emitted drew the other.
    /// </para>
    /// <para>
    /// The live symptom was entity guide sections 5 and 6 inverted on screen - the
    /// month labels sat in the upper row and the year in the lower one - and nothing
    /// caught it because the two computations each looked locally correct. It was
    /// invisible in the golden fixtures, which build from Core with their own band
    /// heights, and appeared only once the bands were positioned against real
    /// measured rows.
    /// </para>
    /// <para>
    /// Consuming the geometry makes the two incapable of disagreeing. The horizontal
    /// extents still come from the sequence, because each band is one rectangle PER
    /// year or per period; only the shared vertical placement is taken from here.
    /// </para>
    /// </remarks>
    private static void AddHeaders(
        List<ScenePrimitive> primitives,
        FrameBandsRequest request,
        BandSequence sequence,
        ChartFrameGeometry geometry)
    {
        for (int index = 0; index < sequence.Years.Count; index++)
        {
            BandInterval year = sequence.Years[index];
            string id = $"chart:year:{year.Start.Year}";
            RectD bounds = new(year.Left, geometry.YearBounds.Y, year.Width, geometry.YearBounds.Height);
            primitives.Add(
                new SceneRect(id, SceneOwnerId.Chart, ZLayer.Frame, bounds, request.Theme.YearHeader)
            );
            // The year row owns the top edge and the year/period seam, and only the last
            // cell draws a right edge (owner ruling 2026-11-27).
            AddHeaderBorder(
                primitives,
                request,
                id,
                bounds,
                drawRight: index == sequence.Years.Count - 1,
                drawTop: true,
                drawBottom: true);
            if (year.ShowLabel)
            {
                primitives.Add(
                    new SceneText(
                        // A header label names its parent by appending ":label" to
                        // the parent's identifier, the same convention the period
                        // header below and the row description label already use.
                        // The year header previously used a "chart:year-label:"
                        // prefix, so the two header kinds disagreed about how a
                        // child names its parent - and a renderer reconciles on
                        // exactly this text (R3.17).
                        $"{id}:label",
                        SceneOwnerId.Chart,
                        ZLayer.Frame,
                        year.Label,
                        bounds,
                        request.Theme.YearHeader,
                        GanttTextAlignment.Centre
                    )
                );
            }
        }

        for (int index = 0; index < sequence.Periods.Count; index++)
        {
            BandInterval period = sequence.Periods[index];
            string id = $"chart:period:{period.Start.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture)}";
            RectD bounds = new(
                period.Left,
                geometry.PeriodBounds.Y,
                period.Width,
                geometry.PeriodBounds.Height
            );
            primitives.Add(new SceneRect(id, SceneOwnerId.Chart, ZLayer.Frame, bounds, request.Theme.PeriodHeader));
            // A period cell owns its left edge and, if it is the last, its right edge. Its
            // top is the year row's bottom and its bottom is chart:plot:top, so drawing
            // either here would put two coincident lines in the scene (D8).
            AddHeaderBorder(
                primitives,
                request,
                id,
                bounds,
                drawRight: index == sequence.Periods.Count - 1,
                drawTop: false,
                drawBottom: false);
            if (period.ShowLabel)
            {
                primitives.Add(
                    new SceneText(
                        $"{id}:label",
                        SceneOwnerId.Chart,
                        ZLayer.Frame,
                        period.Label,
                        bounds,
                        request.Theme.PeriodHeader,
                        GanttTextAlignment.Centre
                    )
                );
            }
        }
    }

    /// <summary>
    /// Draws the edges one header band owns, so each year and each period reads as a
    /// separate label cell without any edge being drawn twice.
    /// </summary>
    /// <param name="primitives">The primitive list to append to.</param>
    /// <param name="request">The frame/band request.</param>
    /// <param name="id">The band rect's identifier; each border line appends its own suffix.</param>
    /// <param name="bounds">The band cell's rectangle.</param>
    /// <param name="drawRight">Whether this is the last cell in its row, which owns the row's right edge.</param>
    /// <param name="drawTop">Whether this row owns its top edge.</param>
    /// <param name="drawBottom">Whether this row owns its bottom edge.</param>
    /// <remarks>
    /// <para>
    /// The label cells are boxed, not just filled (owner ruling 2026-11-15). Two adjacent
    /// month labels on a neutral fill ran together, while the table's own header row beside
    /// them is a grid of cells. The border takes the MAJOR weight and colour - the same
    /// line the table's outside edge takes.
    /// </para>
    /// <para>
    /// <b>Each edge is drawn by exactly one band (owner ruling 2026-11-27).</b> The old
    /// implementation boxed every cell, so each shared vertical edge was emitted twice and
    /// the year/period seam was emitted once per period cell plus the year's own bottom.
    /// Now a cell always draws its left edge, only the last cell draws a right edge, and
    /// the caller decides whether the row owns its top and bottom. A shared edge with
    /// another band is that band's, which is the same rule <c>PanelBuilder</c> applies to
    /// its cell grid.
    /// </para>
    /// </remarks>
    private static void AddHeaderBorder(
        List<ScenePrimitive> primitives,
        FrameBandsRequest request,
        string id,
        RectD bounds,
        bool drawRight,
        bool drawTop,
        bool drawBottom)
    {
        SceneStyle style = request.Theme.MajorGrid;
        if (drawTop)
        {
            primitives.Add(
                new SceneLine($"{id}:border:top", SceneOwnerId.Chart, ZLayer.Frame, new PointD(bounds.Left, bounds.Top), new PointD(bounds.Right, bounds.Top), style)
            );
        }

        if (drawBottom)
        {
            primitives.Add(
                new SceneLine($"{id}:border:bottom", SceneOwnerId.Chart, ZLayer.Frame, new PointD(bounds.Left, bounds.Bottom), new PointD(bounds.Right, bounds.Bottom), style)
            );
        }

        primitives.Add(
            new SceneLine($"{id}:border:left", SceneOwnerId.Chart, ZLayer.Frame, new PointD(bounds.Left, bounds.Top), new PointD(bounds.Left, bounds.Bottom), style)
        );

        if (drawRight)
        {
            primitives.Add(
                new SceneLine($"{id}:border:right", SceneOwnerId.Chart, ZLayer.Frame, new PointD(bounds.Right, bounds.Top), new PointD(bounds.Right, bounds.Bottom), style)
            );
        }
    }

    private static void AddTitle(
        List<ScenePrimitive> primitives,
        List<SceneWarning> warnings,
        FrameBandsRequest request,
        ChartFrameGeometry geometry,
        ITextWidthMeasurer textMeasurer
    )
    {
        if (geometry.TitleBounds is not { } title)
        {
            return;
        }

        string text = request.ChartTitle;
        if (textMeasurer.TryMeasure(text, out double width) && width > title.Width)
        {
            warnings.Add(new SceneWarning(SceneOwnerId.Chart, _titleOverflowCode, "Chart title was truncated with an ellipsis."));
            text = Ellipsize(text, title.Width, textMeasurer);
        }

        primitives.Add(new SceneRect("chart:title-band", SceneOwnerId.Chart, ZLayer.Title, title, request.Theme.Title));
        primitives.Add(
            new SceneText("chart:title-text", SceneOwnerId.Chart, ZLayer.Title, text, title, request.Theme.Title, GanttTextAlignment.Centre)
        );
    }

    private static void AddGrid(
        List<ScenePrimitive> primitives,
        FrameBandsRequest request,
        RectD plotSpan)
    {
        // On the LIVE sheet a stroke is drawn INSIDE the rectangle it closes. The plot's
        // left edge is the table's right edge, and the panel's last cell fill covers
        // everything to the left of it, so a line centred on the boundary lost its left
        // half to the cell and read as no line at all (live report 2026-11-15: "still no
        // separating line between the table and the chart"). The two edge lines therefore
        // move inwards by half their own stroke. The export compositions are unaffected:
        // nothing there abuts the plot, so their geometry stays exactly as specified.
        double halfStroke = request.SheetCoordinates
            ? (request.Theme.MajorGrid.OutlineWidthPt ?? request.MajorBoundaryPt) / 2d
            : 0d;

        // The plot's two edge lines are the ONLY vertical lines in the plot (owner ruling
        // 2026-11-27). The interior period grid and the December year boundaries are gone:
        // the alternating bands are the period separation, and the header cells carry the
        // period boundaries above the plot. Both edges are emitted unconditionally, so the
        // plot's rectangle is complete on all four sides in every composition - the old
        // `ShowMajorGrid` gate could leave it open at the sides while its top and bottom
        // were still drawn.
        //
        // They take the MAJOR weight (owner ruling 2026-11-15): every BORDER on the sheet
        // is one weight - the table's lines, the year and period cells, this plot's
        // rectangle, and the frame.
        primitives.Add(
            new SceneLine(
                "chart:grid:edge:left",
                SceneOwnerId.Chart,
                ZLayer.Frame,
                new PointD(request.PlotBounds.Left + halfStroke, plotSpan.Y),
                new PointD(request.PlotBounds.Left + halfStroke, plotSpan.Bottom),
                request.Theme.MajorGrid
            )
        );
        primitives.Add(
            new SceneLine(
                "chart:grid:edge:right",
                SceneOwnerId.Chart,
                ZLayer.Frame,
                new PointD(request.PlotBounds.Right - halfStroke, plotSpan.Y),
                new PointD(request.PlotBounds.Right - halfStroke, plotSpan.Bottom),
                request.Theme.MajorGrid
            )
        );

        // The plot's BOTTOM border (owner report 2026-11-15: "there is an edge line at the
        // bottom and left of the plot which is not plotting"). The closing line below the
        // plot terminates the band overhang and lives in the 0.25pt anchor row; it is not
        // the plot's own bottom edge. This line is.
        //
        // It is emitted in EVERY composition, because an export composition has no anchor
        // row and therefore no closing line: without this edge the copy's plot was open at
        // the bottom (owner report 2026-11-19, after the copy stopped carrying the anchor
        // row). On the live sheet it is drawn half a stroke INSIDE the last body row,
        // because that row's own fill clips the outer half. An export composition draws its
        // own panel, has no cells to clip it, and ends that panel on the same boundary, so
        // there it lands exactly on `PlotBounds.Bottom` and closes the plot and the copied
        // table with one shared rule.
        primitives.Add(
            new SceneLine(
                "chart:plot:bottom",
                SceneOwnerId.Chart,
                ZLayer.Frame,
                new PointD(request.PlotBounds.Left, request.PlotBounds.Bottom - halfStroke),
                new PointD(request.PlotBounds.Right, request.PlotBounds.Bottom - halfStroke),
                request.Theme.MajorGrid
            )
        );

        // The plot's TOP edge - the period band's own bottom - completes the rectangle.
        // The band above it is a filled rect and the body below is the user's cells, so
        // without this line the labels and the first lane share an edge with nothing
        // between them (owner report 2026-11-15: the plot's border was a backwards L).
        // Same weight as the other three sides and as every other border on the sheet.
        primitives.Add(
            new SceneLine(
                "chart:plot:top",
                SceneOwnerId.Chart,
                ZLayer.Frame,
                new PointD(request.PlotBounds.Left, request.PlotBounds.Top + halfStroke),
                new PointD(request.PlotBounds.Right, request.PlotBounds.Top + halfStroke),
                request.Theme.MajorGrid
            )
        );
    }

    /// <summary>
    /// Emits the closing line at the plot's data boundary (ADR-0038 D3).
    /// </summary>
    /// <param name="primitives">The primitive list to append to.</param>
    /// <param name="request">The frame/band request.</param>
    /// <remarks>
    /// <para>
    /// <b>It is not the bottom frame.</b> <c>chart:frame:bottom</c> closes the chart at
    /// the bottom of its padding row and stays exactly where ADR-0031 D2 put it; this
    /// line closes the plot at the boundary of the data. Two lines are the intent, not
    /// an artefact of two code paths writing to the same edge: the rejected
    /// alternative was a single frame line at <c>plotBottom + extension</c>, which
    /// would have made the chart's bottom margin 0.75pt instead of the padding row's
    /// 5.75pt and broken ADR-0031 D2 in the process.
    /// </para>
    /// <para>
    /// <b>Its job is also to cover the overhang.</b> The bands now reach
    /// <c>plotBottom + anchor + w/2</c>, which is the line's own centre, so the band
    /// bottom lands under the stroke rather than beside it. <see cref="ZLayer.Frame"/>
    /// (80) puts it above the bands (10) and the grid (20), so the join reads as one
    /// terminated stack instead of bands fading out mid-cell.
    /// </para>
    /// </remarks>
    private static void AddClosingLine(List<ScenePrimitive> primitives, FrameBandsRequest request)
    {
        // With no anchor row there is no overhang and nothing to terminate, so no line
        // is emitted at all. Emitting one would draw a stroke across the plot's own
        // bottom edge with no band behind it -- a visible rule that closes nothing.
        // The plot is still closed there: `chart:plot:bottom` (AddGrid) is emitted in
        // every composition, and that is what gives an anchor-less export its bottom rule.
        if (!PlotSpanGeometry.HasAnchorRow(request.ChartAnchorRowHeightPt))
        {
            return;
        }

        double closingPt = PlotSpanGeometry.ClosingLineBottomPt(
            request.PlotBounds.Bottom,
            request.ChartAnchorRowHeightPt,
            request.MajorBoundaryPt);

        primitives.Add(
            new SceneLine(
                "chart:plot-closing",
                SceneOwnerId.Chart,
                ZLayer.Frame,
                new PointD(request.PlotBounds.Left, closingPt),
                new PointD(request.PlotBounds.Right, closingPt),

                // The plot's bottom BORDER, and therefore the same weight as the other three
                // sides (owner ruling 2026-11-15). Its other job - terminating the band
                // overhang - is unaffected by changing the weight.
                request.Theme.MajorGrid
            )
        );
    }

    private static void AddOuterFrame(List<ScenePrimitive> primitives, FrameBandsRequest request, RectD bounds)
    {
        // ADR-0048: a LIVE chart's border encloses the visible data table as well as
        // the plot, so the top and bottom rules run from the table's first column to
        // the plot's last and a vertical rule closes the rectangle at the table's
        // start. The union takes the chart's own top and bottom (the chart's margins)
        // and the table's left, so the frame is ONE rectangle rather than a step.
        //
        // Only the BORDER uses the union. The background, the bands, the grid and
        // the closing line keep the plot's own rectangle: a background over the
        // table would paint the user's own cells.
        //
        // The export compositions draw their own panel, so they pass no data-panel
        // rectangle and keep the border exactly where it was.
        RectD outline = request.DataPanelBounds is { } dataPanel
            ? Union(bounds, dataPanel)
            : bounds;

        SceneStyle style = request.Theme.MajorGrid;

        // On the LIVE sheet the frame's left edge sits on the sheet's own left edge (the
        // leading gutter is its left margin, ADR-0059), so half of a stroke centred there
        // fell outside the worksheet and the border read as three sides (live report
        // 2026-11-15: "partial border around the chart ... extend it to wrap around the
        // entire chart area"). The same rule the plot's edge lines now follow applies to
        // all four: a live stroke is drawn INSIDE the rectangle it closes. Each centre
        // line therefore moves inwards by half its own width, while its EXTENT still
        // spans the whole outline -- so the corners stay closed and overlap, instead of
        // each side stopping half a stroke short and notching the corner.
        double half = request.SheetCoordinates
            ? (style.OutlineWidthPt ?? request.MajorBoundaryPt) / 2d
            : 0d;
        double top = outline.Top + half;
        double bottom = outline.Bottom - half;
        double left = outline.Left + half;
        double right = outline.Right - half;

        primitives.Add(
            new SceneLine(
                "chart:frame:top",
                SceneOwnerId.Chart,
                ZLayer.Frame,
                new PointD(outline.Left, top),
                new PointD(outline.Right, top),
                style
            )
        );
        primitives.Add(
            new SceneLine(
                "chart:frame:bottom",
                SceneOwnerId.Chart,
                ZLayer.Frame,
                new PointD(outline.Left, bottom),
                new PointD(outline.Right, bottom),
                style
            )
        );
        primitives.Add(
            new SceneLine(
                "chart:frame:left",
                SceneOwnerId.Chart,
                ZLayer.Frame,
                new PointD(left, outline.Top),
                new PointD(left, outline.Bottom),
                style
            )
        );
        primitives.Add(
            new SceneLine(
                "chart:frame:right",
                SceneOwnerId.Chart,
                ZLayer.Frame,
                new PointD(right, outline.Top),
                new PointD(right, outline.Bottom),
                style
            )
        );
    }

    private static bool ValidGeometry(FrameBandsRequest request) =>
        request.PanelBounds.Width > 0
        && request.PanelBounds.Height > 0
        && request.PlotBounds.Width > 0
        && request.PlotBounds.Height > 0
        && GeometryMath.ApproximatelyEqual(request.TimeScale.PlotLeftPt, request.PlotBounds.Left)
        && GeometryMath.ApproximatelyEqual(request.TimeScale.PlotRightPt, request.PlotBounds.Right)
        && IsValidPadding(request.Padding)
        && IsFinitePositive(request.TitleBandHeightPt)
        && IsFinitePositive(request.YearBandHeightPt)
        && IsFinitePositive(request.PeriodBandHeightPt)
        && IsFiniteNonNegative(request.MinimumHeaderLabelWidthPt)
        && IsFiniteNonNegative(request.PeriodLabelReferencePlotWidthPt)
        && IsFiniteNonNegative(request.PlotBandHeaderOverlapPt)
        && IsFiniteNonNegative(request.ChartAnchorRowHeightPt)
        && IsFinitePositive(request.MajorBoundaryPt);

    /// <summary>
    /// Every side of the padding must be a finite, non-negative number.
    /// </summary>
    /// <remarks>
    /// <b>All four sides are checked, not the maximum.</b> ADR-0031 D1 made the
    /// padding per-side, and a check that only looked at one member would accept a
    /// request whose <c>BottomPt</c> was negative while its other three were sound -
    /// producing chart bounds that extended <em>above</em> their own content, a
    /// rectangle no caller asked for and nothing downstream would report.
    /// </remarks>
    private static bool IsValidPadding(ChartPaddingPt padding) =>
        IsFiniteNonNegative(padding.LeftPt)
        && IsFiniteNonNegative(padding.TopPt)
        && IsFiniteNonNegative(padding.RightPt)
        && IsFiniteNonNegative(padding.BottomPt);

    private static bool ValidTheme(FrameBandsTheme theme) =>
        theme.Background is not null
        && theme.AlternateBand is not null
        && theme.MajorGrid is not null
        && theme.YearHeader is not null
        && theme.PeriodHeader is not null
        && theme.Title is not null;

    private static bool IsFiniteNonNegative(double value) => double.IsFinite(value) && value >= 0;

    private static bool IsFinitePositive(double value) => double.IsFinite(value) && value > 0;

    /// <summary>
    /// Truncates the title to the available width through the shared
    /// <see cref="LabelText"/> helper, so the chart title and the R3.6 description
    /// labels truncate by one implementation and one marker.
    /// </summary>
    private static string Ellipsize(string text, double availableWidth, ITextWidthMeasurer measurer) =>
        measurer.TryMeasure(text, out double width) && width <= availableWidth
            ? text
            : LabelText.Ellipsize(text, availableWidth, new WidthOnlyMetrics(measurer));

    private static RectD Union(params RectD[] rectangles)
    {
        double left = rectangles.Min(rectangle => rectangle.Left);
        double top = rectangles.Min(rectangle => rectangle.Top);
        double right = rectangles.Max(rectangle => rectangle.Right);
        double bottom = rectangles.Max(rectangle => rectangle.Bottom);
        return new RectD(left, top, right - left, bottom - top);
    }

    private static FrameBandsCreationOutcome Refused(FrameBandsRefusal refusal) => new(null, refusal);
}
