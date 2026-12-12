namespace GanttCreator.Core.Scene;

/// <summary>
/// Every input <see cref="SceneBuilder"/> needs that Core cannot measure itself.
/// </summary>
/// <remarks>
/// Core is Office-free and offline, so measured geometry is a dependency rather
/// than a computation: a Phase 4/5 adapter reads the live Excel column widths and
/// supplies <see cref="Grid"/> and the bounds. <see cref="SceneBuilder"/> consumes
/// them and never re-measures or silently defaults a missing measurement.
/// </remarks>
public sealed record SceneBuildRequest
{
    /// <summary>Gets the validated events to render, in any order.</summary>
    public IReadOnlyList<GanttEvent> Events { get; init; } = [];

    /// <summary>Gets whether this request intentionally represents a valid empty chart.</summary>
    /// <remarks>Defaults to false for exports and callers that require at least one scene entity.</remarks>
    public bool AllowEmptyEvents { get; init; }

    /// <summary>Gets the named-style registry used to resolve each event's style.</summary>
    public GanttStyleRegistry Registry { get; init; } = GanttStyleRegistry.Empty;

    /// <summary>
    /// Gets the resolved size preset this composition was built against (R4.7H D7).
    /// The preset is carried so a caller, a diagnostic, and a test can all name the
    /// budget the chart was composed for. It is <b>not</b> re-read here:
    /// <see cref="PlotBounds"/> is already the resolver's output, so deriving the plot
    /// twice from the same preset is exactly the second authority D1 forbids.
    /// </summary>
    public SizePreset? Preset { get; init; }

    /// <summary>Gets the caller-supplied measured panel cell grid.</summary>
    public PanelCellGrid? Grid { get; init; }

    /// <summary>
    /// Gets whether a lane's vertical geometry is anchored to its measured worksheet
    /// row (ADR-0034 D1).
    /// </summary>
    /// <remarks>
    /// Defaults to <see langword="false"/>, so every existing composition keeps the
    /// stacking it has always had and only a caller that has measured a worksheet asks
    /// for anchoring. The LIVE request factory sets it; an export composition has no
    /// worksheet rows to coincide with and leaves it off. Anchoring needs
    /// <see cref="Grid"/>, so a request that asks for it without a grid is refused
    /// rather than silently stacked.
    /// </remarks>
    public bool AnchorLanesToRows { get; init; }

    /// <summary>
    /// Gets the caller-supplied measured plot bounds. These must be the output of
    /// <see cref="PlotGeometryResolver"/> (R4.7H D1); the architecture test fails if a
    /// second construction site appears.
    /// </summary>
    public RectD? PlotBounds { get; init; }

    /// <summary>Gets the single injected text-metrics seam.</summary>
    public ITextMetrics? Metrics { get; init; }

    /// <summary>Gets the resolved lane layout metrics.</summary>
    public LaneLayoutMetrics? LaneMetrics { get; init; }

    /// <summary>Gets the resolved frame/band styles.</summary>
    public FrameBandsTheme? FrameTheme { get; init; }

    /// <summary>Gets the resolved data-panel styles, or null to omit the panel.</summary>
    /// <remarks>
    /// Carrying a value here for a
    /// <see cref="SceneCompositionProfile.LiveExcel"/> build is refused as
    /// <see cref="SceneBuilderRefusal.LiveProfileCarriesPanel"/>. The rule lives on
    /// <see cref="SceneCompositionProfiles"/>; this member only records what it
    /// means for a caller.
    /// </remarks>
    public PanelTheme? Panel { get; init; }

    /// <summary>
    /// Gets the composition profile this request is for (R4.8A D4), which decides
    /// whether <see cref="Panel"/> may be supplied at all.
    /// </summary>
    /// <remarks>
    /// Defaults to <see cref="SceneCompositionProfile.LiveExcel"/> rather than to a
    /// profile that draws a panel. The default is the safe direction: a caller who
    /// forgets to set a profile gets the profile that refuses a panel, never one
    /// that silently draws a replica over the user's cells.
    /// </remarks>
    public SceneCompositionProfile Profile { get; init; } = SceneCompositionProfile.LiveExcel;

    /// <summary>Gets the inclusive plot start date.</summary>
    public DateOnly PlotStart { get; init; }

    /// <summary>Gets the inclusive plot finish date.</summary>
    public DateOnly PlotFinish { get; init; }

    /// <summary>Gets the selected calendar scale.</summary>
    public GanttTimeScale Scale { get; init; } = GanttTimeScale.Month;

    /// <summary>Gets the selected period label format.</summary>
    public GanttPeriodLabelFormat PeriodLabelFormat { get; init; } = GanttPeriodLabelFormat.MMM;

    /// <summary>Gets the selected event-date display format.</summary>
    public GanttDateDisplayFormat DateFormat { get; init; } = GanttDateDisplayFormat.DdMMyyyy;

    /// <summary>Gets the chart title, or null when untitled.</summary>
    public string? Title { get; init; }

    /// <summary>Gets whether alternating plot bands are emitted.</summary>
    public bool AlternateBanding { get; init; } = true;

    /// <summary>Gets the year-header band height.</summary>
    public double YearBandHeightPt { get; init; }

    /// <summary>Gets the period-header band height.</summary>
    public double PeriodBandHeightPt { get; init; }

    /// <summary>Gets the title strip height.</summary>
    public double TitleBandHeightPt { get; init; }

    /// <summary>
    /// Gets the margin between the panel/plot union and the chart frame, per side.
    /// </summary>
    /// <remarks>
    /// Per side rather than one scalar (ADR-0031 D1). A live chart passes zero on
    /// the left so the plot sits flush against the data table, and the measured
    /// padding row heights top and bottom. An export request passes
    /// <see cref="ChartPaddingPt.Uniform"/> and behaves exactly as before.
    /// </remarks>
    public ChartPaddingPt ChartPadding { get; init; }

    /// <summary>Gets the minimum visible period-label width.</summary>
    public double MinimumHeaderLabelWidthPt { get; init; }

    /// <summary>
    /// Gets the plot width a period label's fit is judged against, or zero to judge it
    /// by the measured plot width.
    /// </summary>
    /// <remarks>
    /// From the <c>PeriodLabelReferencePlotWidthPt</c> metric token. Without it the
    /// visible column set decides whether every period label exists, because the band
    /// widths derive from the plot width and the plot's left edge is the table's right
    /// edge (ADR-0041 amendment).
    /// </remarks>
    public double PeriodLabelReferencePlotWidthPt { get; init; }

    /// <summary>Gets the major boundary/frame line width.</summary>
    public double MajorBoundaryPt { get; init; }

    /// <summary>
    /// Gets how far the plot-spanning shapes extend up into the header row so Excel's
    /// cell anchoring stretches them when a row is added at the top (ADR-0037 D1).
    /// </summary>
    /// <remarks>
    /// The default is the code-owned <c>PlotBandHeaderOverlapPt</c> catalogue value
    /// rather than zero, for the same reason <see cref="RowHeightPt"/> defaults rather
    /// than zero: a caller that forgot this would silently get the unpainted-plot
    /// behaviour back, which is exactly the defect this exists to remove. Zero is still
    /// a legal value and reproduces the prior geometry exactly.
    /// </remarks>
    public double PlotBandHeaderOverlapPt { get; init; } =
        GanttCatalogues.Metrics.First(token => token.Name == "PlotBandHeaderOverlapPt").DefaultValue;

    /// <summary>
    /// Gets the reserved anchor row's height, which is how far the plot-spanning
    /// shapes extend down so Excel's cell anchoring stretches them when a row is
    /// added at the bottom of the body (ADR-0038 D1).
    /// </summary>
    /// <remarks>
    /// <para>
    /// The default is the code-owned <c>ChartAnchorRowHeightPt</c> catalogue value for
    /// the same reason <see cref="PlotBandHeaderOverlapPt"/> defaults rather than zero:
    /// a caller that forgot this would silently get the unpainted-footer behaviour
    /// back, which is exactly the defect this exists to remove. Zero is still a legal
    /// value and reproduces the prior geometry exactly.
    /// </para>
    /// <para>
    /// <b>Not the mirror of <see cref="PlotBandHeaderOverlapPt"/>, and the difference
    /// is load-bearing.</b> The top is an overlap into the header row because a row
    /// above the plot would paint over user content. The bottom cannot be an overlap:
    /// every insert targets one row past the body, so the bottom edge needs a cell
    /// anchor strictly below that point, and only a reserved row creates one.
    /// </para>
    /// </remarks>
    public double ChartAnchorRowHeightPt { get; init; } =
        GanttCatalogues.Metrics.First(token => token.Name == "ChartAnchorRowHeightPt").DefaultValue;

    /// <summary>Gets the milestone diamond tip-to-tip size.</summary>
    public double MilestoneSizePt { get; init; }

    /// <summary>
    /// No longer a request input. The critical-interval overlay's height is half
    /// the resolved style's <c>ActivityHeightPt</c>, so the retired
    /// <c>CriticalLinePt</c> thickness token has no remaining role here
    /// (ADR-0027 D4, owner ruling 2026-09-30). It was previously a defaulted
    /// property that nothing populated, so a caller that forgot it silently
    /// passed 0 and the overlay refused — a missing entity, not a wrong-looking
    /// one. Removing the field makes that unrepresentable.
    /// </summary>

    /// <summary>Gets the delineator line width, from the <c>DelineatorLinePt</c> token.</summary>
    public double DelineatorLinePt { get; init; }

    /// <summary>Gets the gap between a shape bound and an external label.</summary>
    public double LabelGapPt { get; init; }

    /// <summary>
    /// Gets the label box height, which is one worksheet row (owner ruling).
    /// </summary>
    /// <remarks>
    /// This was <c>LabelHeightPt</c>, a 10pt single-line height drawn from its own
    /// catalogue token, inside an 18pt row - so the label box was shorter than the
    /// row it belonged to and the text sat slightly above the bar's centre. The box
    /// is now the row height, and the <c>LabelHeightPt</c> token no longer feeds it.
    /// The default is the code-owned <c>GanttRowHeightPt</c> catalogue value rather
    /// than zero: a zero height would make every label box degenerate, and the
    /// planner accepts zero as valid rather than refusing it.
    /// </remarks>
    public double RowHeightPt { get; init; } =
        GanttCatalogues.Metrics.First(token => token.Name == "GanttRowHeightPt").DefaultValue;

    /// <summary>Gets the vertical gap between stacked same-date delineator labels.</summary>
    public double DelineatorStackGapPt { get; init; }

    /// <summary>Gets the resolved description-label text style, or null to omit them.</summary>
    public SceneStyle? LabelStyle { get; init; }

    /// <summary>Gets whether section 23 start and finish date labels are emitted.</summary>
    public bool ShowDateLabels { get; init; } = true;
}


/// <summary>The built scene plus the scale every date-to-X mapping came from.</summary>
/// <param name="Scene">The deterministically ordered scene.</param>
/// <param name="TimeScale">The time scale the geometry was derived from.</param>
public sealed record SceneBuildResult(GanttScene Scene, TimeScale TimeScale);

/// <summary>The typed result of attempting to build a scene.</summary>
/// <param name="Result">The successful result, or <see langword="null"/>.</param>
/// <param name="Refusal">The refusal reason, or <see langword="null"/>.</param>
public sealed record SceneBuildOutcome(SceneBuildResult? Result, SceneBuilderRefusal? Refusal)
{
    /// <summary>Gets whether the build succeeded.</summary>
    public bool Succeeded => Result is not null;
}
