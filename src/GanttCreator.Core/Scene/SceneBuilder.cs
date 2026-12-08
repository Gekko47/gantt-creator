namespace GanttCreator.Core.Scene;

/// <summary>The scene warning code carried by an intentionally empty live chart.</summary>
public static class SceneWarningCodes
{
    /// <summary>No row could be drawn, so the chart is empty by decision rather than by failure.</summary>
    public const string EmptyChart = "chart:empty";
}

/// <summary>The reason a scene could not be built.</summary>
public enum SceneBuilderRefusal
{
    /// <summary>The build request was null.</summary>
    NullRequest = 0,

    /// <summary>The request carried no renderable validated events.</summary>
    EmptyEvents = 1,

    /// <summary>The injected text-metrics seam was null.</summary>
    NullMetrics = 2,

    /// <summary>The caller-supplied measured panel grid was null.</summary>
    NullPanelGrid = 3,

    /// <summary>The caller-supplied panel and plot bounds were null.</summary>
    NullBounds = 4,

    /// <summary>The plot range could not be turned into a time scale.</summary>
    InvalidPlotRange = 5,

    /// <summary>The lane metrics or the resolved frame settings were refused.</summary>
    InvalidLayoutSettings = 6,

    /// <summary>
    /// The chart's content would be drawn above the top of the sheet.
    /// </summary>
    /// <remarks>
    /// A live chart's coordinates are the sheet's own, so a band above row 1
    /// cannot be drawn where the model says. Excel clamps it instead, which
    /// moves the band down over the row it belongs to, so the build is refused
    /// rather than silently misplaced (ADR-0047).
    /// </remarks>
    ChartAboveSheet = 11,

    /// <summary>One event's named style could not be resolved to a renderable style.</summary>
    UnresolvableStyle = 7,

    /// <summary>
    /// The hierarchy could not be resolved into render lanes: a parent is missing
    /// or ambiguous, a child names a type that may not be one, or the chain is
    /// deeper than the supported depth.
    /// </summary>
    UnresolvableProjection = 8,

    /// <summary>
    /// A <see cref="SceneCompositionProfile.LiveExcel"/> request carried a data
    /// panel (R4.8A D4).
    /// </summary>
    /// <remarks>
    /// The live worksheet's own cells <em>are</em> the data panel, so a drawn
    /// replica would be drawn on top of the user's own cells rather than beside
    /// them. This was previously expressible-but-unenforced — a caller simply left
    /// <see cref="SceneBuildRequest.Panel"/> null — so the mistake compiled, ran,
    /// and presented as a rendering bug. Refusing makes it a typed, reportable
    /// condition instead.
    /// </remarks>
    LiveProfileCarriesPanel = 9,

    /// <summary>
    /// A lane could not be anchored to its measured worksheet row, so the scene cannot
    /// place it on the row it must coincide with (ADR-0034 D1).
    /// </summary>
    /// <remarks>
    /// Raised when the request asks for row anchoring
    /// (<see cref="SceneBuildRequest.AnchorLanesToRows"/>) and the anchor resolution
    /// refuses — a lane whose owning row is not among the supplied events, a row beyond
    /// the measured body, or a row that measures no height. Refused rather than stacked,
    /// because the stacking is the defect this replaces: it would produce a chart whose
    /// bars sit a row away from their cells with nothing reporting it.
    /// </remarks>
    UnresolvableLaneAnchor = 10,
}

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


/// <summary>
/// Composes the landed R3.4-R3.11 builders into the single entry point the
/// renderers consume. It derives no geometry of its own: every coordinate comes
/// from a builder that already owns its contract.
/// </summary>
/// <remarks>
/// <para>
/// The order is fixed by dependency, not preference. The time scale needs the
/// caller-supplied plot bounds; lane layout needs the events and their resolved
/// heights; <see cref="LaneEventLayout"/> binds each event to the slot centre lane
/// layout derived; the span builder produces each parent's post-plot-clip visible
/// bounds, which the critical overlay clips to and which must therefore exist
/// before overlays run.
/// </para>
/// <para>
/// Every builder refusal is mapped to a typed <see cref="SceneBuilderRefusal"/> and
/// no exception crosses this boundary, because a broken dependency must not read
/// as an ordinary suppression.
/// </para>
/// </remarks>
public static class SceneBuilder
{
    /// <summary>
    /// The default pattern background for a hatched style that names none (ADR-0077).
    /// Entity guide section 18 puts the hatch on a white background; carrying the
    /// concrete white keeps both renderers on the same scene value.
    /// </summary>
    private static readonly ColourHex _hatchBackgroundWhite = ColourHex.Parse("#FFFFFF");

    /// <summary>Attempts to build a complete scene from validated events and measured geometry.</summary>
    /// <param name="request">The typed build request.</param>
    /// <returns>A typed result or refusal.</returns>
    public static SceneBuildOutcome TryBuild(SceneBuildRequest? request)
    {
        if (request is null)
        {
            return Refused(SceneBuilderRefusal.NullRequest);
        }

        // The order is fixed: the panel-first rule is documented on ValidateRequest.
        if (ValidateRequest(request) is { } refusal)
        {
            return Refused(refusal);
        }

        // The plot bounds are the only caller-supplied rectangle. The panel's bounds
        // are derived by PanelBuilder (D-B1), so there is no second measurement of the
        // panel for the frame to disagree with.
        if (request.PlotBounds is not { } plotBounds)
        {
            return Refused(SceneBuilderRefusal.NullBounds);
        }

        // There is deliberately no chart-bounds input. Entity guide section 2
        // defines ChartBounds as the union of the title, data panel, time headers,
        // and plot plus ChartOuterPaddingPt, so the frame builder derives it and the
        // scene is created with that derived value. A caller-supplied chart bounds
        // was a second, contradictory source: the scene could declare bounds the
        // chart:background primitive it contains did not have.

        TimeScaleCreationOutcome scale = TimeScale.TryCreate(
            request.PlotStart,
            request.PlotFinish,
            plotBounds.Left,
            plotBounds.Right);
        if (scale.Scale is not { } timeScale)
        {
            return Refused(SceneBuilderRefusal.InvalidPlotRange);
        }

        if (request.LaneMetrics is not { } laneMetrics)
        {
            return Refused(SceneBuilderRefusal.InvalidLayoutSettings);
        }

        // A hidden row validates but must not render. The visible rows are then split
        // into the four categories the guide treats differently, because collapsing
        // them into one "renderable" list is what made Splitter and Spacer geometry
        // unreachable: a row that occupies vertical space, emits a foreground
        // primitive, and is not lane-bound are three different questions.
        List<GanttEvent> visible =
        [
            .. request.Events.Where(@event => @event.Visible),
        ];

        // Lane participants: every visible row that occupies a lane. §9 lanes, §10
        // Splitter and §11 Spacer all take their position in the lane sequence here.
        List<GanttEvent> laneParticipants =
        [
            .. visible.Where(@event => @event.Type != GanttEntityType.Delineator),
        ];

        // Plot-global entities: §24 makes a Delineator a full-height plot line, not a
        // lane-bound entity, so giving it a lane would reserve vertical space for a row
        // it must not occupy. It is built separately by the delineator pass.
        List<GanttEvent> plotGlobalEntities =
        [
            .. visible.Where(@event => @event.Type == GanttEntityType.Delineator),
        ];

        // "Empty" means no visible scene-producing entity, not "no lane-bound ordinary
        // event". A Delineator renders a line and consumes no lane, so a scene of only
        // delineators is a real scene; refusing it reported a renderable chart as
        // having nothing to draw.
        if (!request.AllowEmptyEvents && laneParticipants.Count == 0 && plotGlobalEntities.Count == 0)
        {
            return Refused(SceneBuilderRefusal.EmptyEvents);
        }

        // R4.7B: resolve the render lane for every event BEFORE any lane geometry is
        // built, so a projected child groups with its parent's lane and no lane grows
        // to accommodate it. Resolving here rather than in the Office layer keeps
        // placement a function of the data, not of how the worksheet was read.
        //
        // Resolution runs over the WHOLE batch, not just the render-visible rows. A
        // child whose parent is present but not rendered is still a valid hierarchy,
        // and resolving over the visible set alone reports it as an unresolvable
        // parent and refuses the whole scene. Only visible parents are mapped into
        // `laneOwnerByEntity` below, so such a child keeps its own row-scoped lane
        // and draws there -- the parent determines lane membership only, and an
        // invisible parent contributes no lane.
        ProjectionResolution projection = ProjectionResolver.Resolve(request.Events);
        if (!projection.Succeeded)
        {
            return Refused(SceneBuilderRefusal.UnresolvableProjection);
        }

        Dictionary<GanttRowId, GanttEvent> visibleById = [];
        foreach (GanttEvent @event in laneParticipants)
        {
            visibleById[@event.Id] = @event;
        }

        Dictionary<GanttRowId, GanttEvent> laneOwnerByEntity = [];
        foreach (EntityProjection resolvedProjection in projection.Projections)
        {
            if (resolvedProjection.IsProjected
                && visibleById.TryGetValue(resolvedProjection.RenderLaneOwnerId, out GanttEvent? owner))
            {
                laneOwnerByEntity[resolvedProjection.SourceEntityId] = owner;
            }
        }

        List<LaneEventInput> laneInputs = [];
        Dictionary<GanttRowId, ResolvedEventStyle> styles = [];

        Dictionary<GanttRowId, SceneStyle> delineatorStyles = [];

        // The resolved label position rides beside the style (owner ruling 2026-11-19): a
        // custom style's DefaultLabelPosition is resolved by GanttStyleResolution and was then
        // dropped, so a delineator row with a blank cell fell back to `Auto` and lost the
        // corner the user chose. Delineators are plot-global, so their position travels in its
        // own map rather than through ResolvedEventStyle, which only lane rows build.
        Dictionary<GanttRowId, GanttLabelPosition> delineatorLabelPositions = [];

        // One lookup for the whole pass: the fallback style and its default label
        // position are the same preset, so resolving the key twice per row was two
        // answers to one question. The key is a code-owned constant, never input.
        GanttStylePreset defaultDelineator = GanttCatalogues.GetPreset("DefaultDelineator");
        foreach (GanttEvent @event in plotGlobalEntities)
        {
            // §24 draws the line from the resolved line style, but a Delineator has
            // no named-style default in the registry, so an unresolvable one is NOT a
            // broken workbook: it falls back to the code-owned DefaultDelineator
            // preset rather than refusing the whole scene. Only Types that *have* a
            // default are refused when it cannot resolve.
            bool delineatorResolved =
                TryResolveStyle(request.Registry, @event, out ResolvedEventStyle? resolved) && resolved is not null;
            delineatorStyles[@event.Id] = delineatorResolved
                ? resolved!.Style
                : CataloguePresetStyle(defaultDelineator);
            delineatorLabelPositions[@event.Id] = @event.LabelPosition
                ?? resolved?.LabelPosition
                ?? defaultDelineator.DefaultLabelPosition;
        }

        foreach (GanttEvent @event in laneParticipants)
        {
            // A Splitter and a Spacer have no named style in the registry, and
            // GanttStyleResolver deliberately refuses a blank key rather than
            // guessing, so requiring resolution would refuse a valid workbook. They
            // take the code-owned preset instead — the same authority the delineator
            // fallback uses, and the same one a registry that *does* carry the style
            // resolves to, so both paths agree. Every other Type is refused when it
            // cannot resolve, which is the R2.7c Custom Activity rule.
            SceneStyle style;
            if (TryResolveStyle(request.Registry, @event, out ResolvedEventStyle? resolved) && resolved is not null)
            {
                style = resolved.Style;
            }
            else if (LaneOrdering.OwnsItsOwnLane(@event))
            {
                style = CataloguePresetStyle(
                    EntityTypeCatalog.GetDefinition(@event.Type)!.DefaultStyleKey);
            }
            else
            {
                return Refused(SceneBuilderRefusal.UnresolvableStyle);
            }

            // A fixed-height lane takes its height from the resolved metrics rather
            // than from the style's activity height, which a Splitter or Spacer preset
            // does not carry. Passing the height the lane will actually occupy keeps
            // the input honest instead of relying on the fixed-lane branch ignoring it.
            // Every type is listed explicitly, per the repo's exhaustive-switch
            // convention, so a type added later cannot silently take the 0 default.
            ResolvedEventStyle? heightSource = resolved;
            double heightPt = @event.Type switch
            {
                GanttEntityType.Splitter => laneMetrics.SplitterHeightPt,
                GanttEntityType.Spacer => laneMetrics.SpacerHeightPt,
                GanttEntityType.AsBuiltActivity
                    or GanttEntityType.AsPlannedActivity
                    or GanttEntityType.BaselineActivity
                    or GanttEntityType.CriticalInterval
                    or GanttEntityType.DelayEvent
                    or GanttEntityType.AsBuiltProcurement
                    or GanttEntityType.AsPlannedProcurement
                    or GanttEntityType.BaselineProcurement
                    or GanttEntityType.CustomActivity
                    or GanttEntityType.AsBuiltMilestone
                    or GanttEntityType.AsPlannedMilestone
                    or GanttEntityType.BaselineMilestone
                    or GanttEntityType.CriticalMilestone
                    or GanttEntityType.CustomMilestone => heightSource?.HeightPt ?? 0,

                // A Delineator never reaches this loop — §24 makes it a plot-global
                // entity — so it is listed rather than defaulted, per the repo's
                // exhaustive-switch convention. The discard arm remains because an
                // unnamed enum value would otherwise be a compile error rather than
                // a visible decision; it resolves to the same zero a style-less row
                // has always contributed.
                GanttEntityType.Delineator => 0,
                _ => 0,
            };

            styles[@event.Id] = new ResolvedEventStyle(
                style,
                heightPt,
                resolved?.MilestoneSizePt ?? 0,
                resolved?.LabelPosition ?? GanttLabelPosition.Auto);
            _ = laneOwnerByEntity.TryGetValue(@event.Id, out GanttEvent? laneOwner);
            laneInputs.Add(new LaneEventInput(@event, heightPt, RenderLaneOwner: laneOwner));
        }

        // ADR-0034 D1: a LIVE composition anchors every lane to the worksheet row it
        // renders on, so a body row that owns no lane (a Delineator, a projected child)
        // leaves its own band empty instead of pulling every later lane upwards. The
        // measured grid is the anchor source and is required, so a request that asks
        // for anchoring without one is refused rather than quietly stacked -- a silent
        // fall back is exactly how a lane ends up one row from its row unreported.
        LaneRowAnchorResolution? rowAnchors = null;
        if (request.AnchorLanesToRows)
        {
            if (request.Grid is not { } anchorGrid)
            {
                return Refused(SceneBuilderRefusal.InvalidLayoutSettings);
            }

            rowAnchors = LaneRowAnchorResolver.TryResolve(laneInputs, request.Events, anchorGrid);
            if (!rowAnchors.Succeeded)
            {
                return Refused(SceneBuilderRefusal.UnresolvableLaneAnchor);
            }
        }

        if (LaneLayoutBuilder.TryBuild(laneInputs, laneMetrics, rowAnchors).Layout is not { } laneLayout)
        {
            return Refused(SceneBuilderRefusal.InvalidLayoutSettings);
        }

        if (LaneEventLayout.TryBuild(laneInputs, laneLayout).Result is not { } placements)
        {
            return Refused(SceneBuilderRefusal.InvalidLayoutSettings);
        }

        List<ScenePrimitive> primitives = [];
        // LaneEventLayout passes `layout.Warnings` through by design, so taking both
        // lists here would add every lane warning twice. SceneValidator keys
        // duplicates by (owner, code) and would report each one as a
        // DuplicateWarning finding against a correct scene. The layout is the
        // authoritative source for lane warnings; the placement feed adds none of
        // its own.
        List<SceneWarning> warnings = [.. laneLayout.Warnings];

        // An intentionally EMPTY live chart says why it is empty (owner ruling 2026-11-16).
        // The orchestrator used to refuse this state outright, which turned "I added my first
        // row and it has no dates yet" into a modal error on a sheet with no chart to protect.
        // The empty scene is built instead and carries its reason, so the Warnings panel
        // reports it rather than a dialog that has already gone.
        if (laneParticipants.Count == 0 && plotGlobalEntities.Count == 0)
        {
            warnings.Add(new SceneWarning(
                SceneOwnerId.Chart,
                SceneWarningCodes.EmptyChart,
                "No row could be drawn because every row has a blocking error. Enter the missing data and refresh."));
        }

        // The critical overlay clips to the parent's post-plot-clip visible span, so
        // the map is filled over the span events before any overlay is built.
        Dictionary<GanttRowId, RectD> parentVisibleBounds = [];
        // The lane layout is lane-relative (it starts at y=0 for the first lane), but
        // every bar, marker, and overlay is placed in chart coordinates. The plot
        // top is therefore added exactly once, here, so no builder re-adds it and
        // the offset cannot be applied twice.
        BuildSpans(placements, styles, timeScale, plotBounds, primitives, warnings, parentVisibleBounds);
        BuildOverlaysAndMilestones(request, placements, styles, timeScale, plotBounds, parentVisibleBounds, primitives, warnings);
        return BuildFramePanelAndScene(request, timeScale, plotBounds, laneLayout, placements, laneParticipants, plotGlobalEntities, delineatorStyles, delineatorLabelPositions, styles, parentVisibleBounds, primitives, warnings);
    }

    /// <summary>
    /// Validates the request inputs that do not bind a value: panel, events, metrics, grid.
    /// </summary>
    /// <returns>The first refusal, or <see langword="null"/> when the request is usable.</returns>
    /// <remarks>
    /// R4.8A D4. The live sheet's real cells are the data panel, so drawing one would
    /// cover the user's own cells.
    ///
    /// The panel check is FIRST, before the content and measurement validations, and
    /// that order is deliberate rather than incidental. A panel on a live request is a
    /// request-construction error: it is true of the request itself, independent of its
    /// events or its measurements, and it is the one condition the caller must fix
    /// before anything else can be diagnosed. Checked after EmptyEvents, an
    /// otherwise-valid live request that merely also carried a panel would be reported
    /// as having no events, and the caller would go looking for rows that were there
    /// all along.
    ///
    /// It is also checked before any geometry is derived, because the panel's bounds
    /// feed the frame rectangle (BuildFramePanelAndScene reads the built panel to size
    /// the chart background) - a live request carrying a panel would otherwise have
    /// produced a wrong frame before anything could notice.
    /// </remarks>
    private static SceneBuilderRefusal? ValidateRequest(SceneBuildRequest request)
    {
        bool panelOnLiveProfile =
            !SceneCompositionProfiles.DrawsDataPanel(request.Profile) && request.Panel is not null;
        bool noEvents = request.Events is null
            || (!request.AllowEmptyEvents && request.Events.Count == 0)
            || request.Events.Any(@event => @event is null);

        // Ordered conditional chain: the first failing input is the reported refusal.
        return panelOnLiveProfile ? SceneBuilderRefusal.LiveProfileCarriesPanel
            : noEvents ? SceneBuilderRefusal.EmptyEvents
            : request.Metrics is null ? SceneBuilderRefusal.NullMetrics
            : request.Grid is null ? SceneBuilderRefusal.NullPanelGrid
            : null;
    }

    /// <summary>One event's resolved scene style and its resolved height.</summary>
    /// <param name="Style">The resolved scene style.</param>
    /// <param name="HeightPt">The resolved activity height from the catalogue.</param>
    /// <param name="MilestoneSizePt">
    /// The resolved milestone diamond size from the style, or zero when the
    /// chart-wide metric applies.
    /// </param>
    /// <remarks>
    /// The milestone size is the one size a <i>user-authored</i> style may
    /// override: the chart-wide metric is the default, and a style the user
    /// created may name its own diamond size. A built-in style always follows
    /// the chart metric, so the chart knob stays live for it.
    /// </remarks>
    /// <param name="LabelPosition">
    /// The resolved label position: the row's own choice, or the style's default when the row
    /// leaves it blank (owner ruling 2026-11-19 — it used to be discarded, so a custom style's
    /// position never reached the delineator and span label builders).
    /// </param>
    private sealed record ResolvedEventStyle(
        SceneStyle Style,
        double HeightPt,
        double MilestoneSizePt,
        GanttLabelPosition LabelPosition = GanttLabelPosition.Auto);

    private static void BuildSpans(
        LaneEventLayoutResult placements,
        IReadOnlyDictionary<GanttRowId, ResolvedEventStyle> styles,
        TimeScale timeScale,
        RectD plotBounds,
        List<ScenePrimitive> primitives,
        List<SceneWarning> warnings,
        Dictionary<GanttRowId, RectD> parentVisibleBounds)
    {
        foreach (LaneEventPlacement placement in placements.Placements)
        {
            GanttEvent @event = placement.Event;
            if (@event.Type is not (GanttEntityType.AsPlannedActivity
                or GanttEntityType.AsBuiltActivity
                or GanttEntityType.BaselineActivity
                or GanttEntityType.CustomActivity
                or GanttEntityType.AsPlannedProcurement
                or GanttEntityType.AsBuiltProcurement
                or GanttEntityType.BaselineProcurement
                or GanttEntityType.DelayEvent))
            {
                continue;
            }

            ResolvedEventStyle resolved = styles[@event.Id];

            // Lane-relative to chart-relative, applied once per placement. The zero
            // width fallback below must use the same centre, or a parentless overlay
            // would clip against a band the bar never had.
            double slotCentreY = placement.SlotCentreY + plotBounds.Top;
            SpanBarCreationOutcome bar = SpanBarBuilder.TryBuild(
                new SpanBarRequest(
                    @event,
                    resolved.Style,
                    slotCentreY,
                    resolved.HeightPt,
                    placement.LaneOrder,
                    placement.EffectiveStackIndex),
                timeScale);
            if (bar.Result is not { } result)
            {
                // A span bar that cannot be placed is not the same as a span that
                // was clipped away: the first is a broken dependency and the second
                // is ordinary geometry. Silently continuing made the two
                // indistinguishable, so a row whose bar vanished reported nothing at
                // all. The other three placement passes (overlay, milestone,
                // delineator) already warn on a refusal, and this is the fourth.
                warnings.Add(new SceneWarning(
                    SceneOwnerId.ForRow(@event.Id),
                    "SpanBarRefused",
                    "The activity bar could not be placed."));
                continue;
            }

            warnings.AddRange(result.Warnings);
            if (result.Primitive is not { } primitive)
            {
                // A span wholly outside the plot emits no bar, but a critical
                // interval parented to it still needs something to clip against, so
                // the slot band is recorded with zero width. The overlay builder
                // clips horizontally against the time scale itself, so only the
                // vertical extent needs to be right.
                parentVisibleBounds[@event.Id] =
                    new RectD(
                        timeScale.PlotLeftPt,
                        slotCentreY - (resolved.HeightPt / 2),
                        0,
                        resolved.HeightPt);
                continue;
            }

            primitives.Add(primitive);
            parentVisibleBounds[@event.Id] = result.VisibleBounds ?? primitive.Bounds;
        }
    }


    private static void BuildOverlaysAndMilestones(
        SceneBuildRequest request,
        LaneEventLayoutResult placements,
        IReadOnlyDictionary<GanttRowId, ResolvedEventStyle> styles,
        TimeScale timeScale,
        RectD plotBounds,
        Dictionary<GanttRowId, RectD> parentVisibleBounds,
        List<ScenePrimitive> primitives,
        List<SceneWarning> warnings)
    {
        foreach (LaneEventPlacement placement in placements.Placements)
        {
            GanttEvent @event = placement.Event;
            ResolvedEventStyle resolved = styles[@event.Id];

            if (@event.Type is GanttEntityType.CriticalInterval)
            {
                // Owner ruling 2026-09-30: the critical interval is an ordinary
                // span. Its horizontal extent comes from its own dates and its
                // vertical placement from its own slot, so there is no parent lookup
                // here at all. `parentVisibleBounds` is still built for span bars,
                // but the critical path does not read it.
                //
                // The slot centre is lane-relative and the overlay is placed in chart
                // coordinates, so the plot top is added here exactly as the span pass
                // and the milestone pass add it. Omitting it drew the critical bar
                // `plotBounds.Top` points above its own lane -- outside the plot, and
                // in the header bands -- which the committed golden recorded rather
                // than caught, because the golden pinned the wrong Y faithfully.
                CriticalOverlayCreationOutcome overlay = CriticalOverlayBuilder.TryBuild(
                    new CriticalOverlayRequest(
                        @event,
                        resolved.Style,
                        resolved.HeightPt,
                        placement.SlotCentreY + plotBounds.Top,
                        placement.LaneOrder,
                        placement.EffectiveStackIndex),
                    timeScale);
                if (overlay.Result is not { } overlayResult)
                {
                    warnings.Add(new SceneWarning(
                        SceneOwnerId.ForRow(@event.Id),
                        "CriticalIntervalNotDrawn",
                        "The critical interval could not be drawn."));
                    continue;
                }

                warnings.AddRange(overlayResult.Warnings);
                if (overlayResult.Primitive is { } overlayPrimitive)
                {
                    primitives.Add(overlayPrimitive);
                }

                continue;
            }

            // Every milestone type is drawn here, including the named custom
            // milestone: a Custom Milestone row is a milestone row, so it must
            // reach the same marker builder as the four built-in kinds. It was
            // missing from this list, so a custom milestone rendered no
            // diamond at all.
            if (@event.Type is not (GanttEntityType.AsPlannedMilestone
                or GanttEntityType.AsBuiltMilestone
                or GanttEntityType.BaselineMilestone
                or GanttEntityType.CriticalMilestone
                or GanttEntityType.CustomMilestone))
            {
                continue;
            }

            // The diamond size: the style's own size when a user-authored
            // style names one, and the chart-wide metric otherwise.
            double milestoneSizePt = resolved.MilestoneSizePt > 0
                ? resolved.MilestoneSizePt
                : request.MilestoneSizePt;

            MilestoneMarkerCreationOutcome marker = MilestoneMarkerBuilder.TryBuild(
                new MilestoneMarkerRequest(
                    @event,
                    resolved.Style,
                    milestoneSizePt,
                    // The same single lane-relative to chart-relative conversion the
                    // span pass applies, so a marker and a bar on one row cannot
                    // disagree about where that row is.
                    placement.SlotCentreY + plotBounds.Top,
                    placement.LaneOrder,
                    placement.EffectiveStackIndex),
                timeScale);
            if (marker.Result is not { } markerResult)
            {
                warnings.Add(new SceneWarning(
                    SceneOwnerId.ForRow(@event.Id),
                    "MilestoneRefused",
                    "The milestone marker could not be placed."));
                continue;
            }

            warnings.AddRange(markerResult.Warnings);
            if (markerResult.Primitive is { } markerPrimitive)
            {
                primitives.Add(markerPrimitive);

                // The marker's own bounds are what its description label anchors to,
                // so they must be recorded exactly as a span's are. Without this the
                // label pass finds no entry for the row and skips the milestone's
                // description entirely -- §22 covers milestone description labels, and
                // §21's §22-priority rank for them is unreachable if they are never
                // planned. The same map is read by the critical-overlay pass, where a
                // milestone is never a parent, so this entry cannot affect clipping.
                parentVisibleBounds[@event.Id] = EnclosingBounds(markerPrimitive.Points);
            }
        }
    }


    /// <summary>
    /// The visible data table's rectangle, in worksheet points (ADR-0048).
    /// </summary>
    /// <param name="grid">The measured data-panel grid.</param>
    /// <returns>The table's rectangle, or <see langword="null"/> when there is no grid.</returns>
    /// <remarks>
    /// <para>
    /// Every edge is MEASURED, so the border follows the table wherever it is.
    /// The left edge is the panel's own origin - the same number the live title
    /// textbox is placed at - so the border's vertical rule and the title's left
    /// edge cannot disagree about where the table starts.
    /// </para>
    /// <para>
    /// The top is the header row's top and the bottom is the last body row's
    /// bottom, so the rectangle is the table itself rather than an approximation
    /// of it. The chart's own top and bottom margins lie outside this rectangle,
    /// and the border is drawn on the union, so those margins are preserved.
    /// </para>
    /// </remarks>
    private static RectD? LiveDataPanelBounds(PanelCellGrid? grid)
    {
        if (grid is null)
        {
            return null;
        }

        // The frame's left edge is the GUTTER's outer edge - the chart's own 4pt left
        // margin - so the frame encloses the same margin on all four sides (owner ruling
        // 2026-11-16: "the left framing border has mistakenly been moved inward ... move it
        // to the edge and reassert the 4pt frame border like the other three sides").
        //
        // It closed on the table's first column between 2026-11-15 and this ruling, because
        // a stroke CENTRED on the worksheet's own left edge was clipped by the host and the
        // left side read as missing. That cause is gone: on the live sheet every frame
        // stroke is drawn inside the rectangle it closes (ADR-0061 D4), so the left rule
        // sits half a stroke inside the gutter's outer edge and is wholly on the sheet.
        // The right edge is the plotted panel's right edge, which is where the live plot
        // starts.
        double left = grid.PanelLeftPt;
        double right = grid.PanelRightPt;
        double top = grid.OriginTopPt - grid.HeaderHeightPt;
        double bottom = grid.OriginTopPt + grid.RowHeightsPt.Sum();

        return new RectD(left, top, right - left, bottom - top);
    }

    private static SceneBuildOutcome BuildFramePanelAndScene(
        SceneBuildRequest request,
        TimeScale timeScale,
        RectD plotBounds,
        LaneLayoutResult laneLayout,
        LaneEventLayoutResult placements,
        IReadOnlyList<GanttEvent> laneParticipants,
        List<GanttEvent> plotGlobalEntities,
        Dictionary<GanttRowId, SceneStyle> delineatorStyles,
        Dictionary<GanttRowId, GanttLabelPosition> delineatorLabelPositions,
        IReadOnlyDictionary<GanttRowId, ResolvedEventStyle> styles,
        Dictionary<GanttRowId, RectD> parentVisibleBounds,
        List<ScenePrimitive> primitives,
        List<SceneWarning> warnings)
    {
        if (request.FrameTheme is not { } frameTheme)
        {
            return Refused(SceneBuilderRefusal.InvalidLayoutSettings);
        }

        // The title band is shown only when a real title exists AND the
        // composition profile actually draws one. ADR-0030 D6: in the LIVE sheet the
        // title is the table's own title cell, written into the reserved row by
        // Initialise, so a drawn title band is not merely redundant - it is drawn
        // over the year band and collides with it. The export profiles keep the band,
        // which is why this is a profile check rather than removing the entity.
        bool showTitle =
            request.Profile != SceneCompositionProfile.LiveExcel
            && !string.IsNullOrWhiteSpace(request.Title);

        // The panel is built FIRST, and its derived bounds are what the frame reads.
        // This is the single-authority decision (D-B1): there is no caller-supplied
        // panel rectangle any more, so the chart background cannot be sized from one
        // rectangle while the panel is drawn in another. It is possible because
        // PanelBuilder needs only the grid, the projected rows, the plot bounds, and
        // the period-header bottom - all of which are known before the frame exists.
        // Its primitives are held back until after the frame so the scene's emission
        // order stays frame-then-panel.
        PanelBuildOutcome? panelOutcome = null;
        if (request.Panel is { } panelTheme)
        {
            // Section 4 fixes the header band's bottom edge to the period header's
            // bottom. The period band sits DIRECTLY above the plot (entity guide
            // §6: "one clipped cell per period below the year band"), so its bottom
            // is the plot's own top edge.
            //
            // This was `PlotBounds.Y - YearBandHeightPt`, which is only correct while
            // the YEAR band is the one adjacent to the plot. R3.5 built the bands the
            // other way round, and FrameBandsBuilder's own AddHeaders contradicted
            // even that - so this expression, the emitted primitives, and the
            // returned ChartFrameGeometry were three different answers to one
            // question. It now reads the plot's top directly, which is correct under
            // the ordering the geometry itself publishes and needs no band height at
            // all, so a future band-height change cannot silently break it.
            //
            // The panel builder cannot know the plot bounds, so they are supplied
            // here and SceneBuilderTests asserts the emitted bottom equals this value.
            //
            // Rows come from the source-row projection, not from lane placements: a
            // Splitter, Spacer, Delineator, or hidden row is a row in the table §3
            // reproduces and has no lane placement, so deriving panel rows from
            // placements silently dropped exactly those rows.
            PanelRowProjectionResult projected = PanelRowProjection.TryProject(
                request.Events,
                request.Grid,
                request.DateFormat);
            if (projected.Refusal is not null)
            {
                return Refused(SceneBuilderRefusal.InvalidLayoutSettings);
            }

            PanelBuildOutcome panel = PanelBuilder.TryBuild(
                new PanelBuildRequest(
                    request.Grid!,
                    projected.Rows,
                    plotBounds,
                    plotBounds.Y,
                    panelTheme));

            // A panel refusal must not be dropped: an empty panel would read as a
            // scene with no data table, which is a silent data loss rather than an
            // error. It reports the existing InvalidLayoutSettings rather than adding
            // a member that could never be positively tested -- AGENTS.md treats an
            // unreachable validator as a defect, exactly as R3.15 D2 removed the dead
            // PlotOutsideChart guard. RowCountMismatch is now genuinely reachable,
            // which is the point of the projection: a source row that failed
            // validation can no longer shift every panel cell below it.
            if (panel.Result is null)
            {
                return Refused(SceneBuilderRefusal.InvalidLayoutSettings);
            }

            panelOutcome = panel;
        }

        // A scene with no panel has no panel rectangle to contribute, so the frame
        // unions the plot and header bands alone. An empty rectangle would be
        // accepted by RectD and would drag the content origin to the origin.
        RectD framePanelBounds = panelOutcome?.Result?.PanelBounds ?? plotBounds;

        // ADR-0048: a LIVE chart's border must enclose the visible data table and
        // the title that sits in its columns, not the plot alone. The live title
        // is an owned textbox placed at the table's first column, so without this
        // the border started at the plot and the chart read as two unrelated
        // objects. The EXPORT compositions draw their own panel and are unaffected.
        RectD? dataPanelBounds = request.Profile == SceneCompositionProfile.LiveExcel
            ? LiveDataPanelBounds(request.Grid)
            : null;

        FrameBandsCreationOutcome frame = FrameBandsBuilder.TryBuild(
            new FrameBandsRequest(
                timeScale,
                request.Scale,
                request.PeriodLabelFormat,
                framePanelBounds,
                plotBounds,
                request.ChartPadding,
                request.TitleBandHeightPt,
                request.YearBandHeightPt,
                request.PeriodBandHeightPt,
                request.MinimumHeaderLabelWidthPt,
                request.MajorBoundaryPt,
                showTitle,
                request.Title ?? string.Empty,
                request.AlternateBanding,
                request.PlotBandHeaderOverlapPt,
                request.ChartAnchorRowHeightPt,
                frameTheme,
                SheetCoordinates: request.Profile == SceneCompositionProfile.LiveExcel,
                DataPanelBounds: dataPanelBounds,
                PeriodLabelReferencePlotWidthPt: request.PeriodLabelReferencePlotWidthPt),
            new TextWidthMeasurer(request.Metrics!));
        if (frame.Result is not { } frameResult)
        {
            // The frame's own refusal is carried through when it is about the
            // sheet, because "the chart would be drawn above row 1" is a
            // different fault from "the layout settings were refused" and the
            // two need different answers.
            return Refused(
                frame.Refusal == FrameBandsRefusal.ContentAboveSheet
                    ? SceneBuilderRefusal.ChartAboveSheet
                    : SceneBuilderRefusal.InvalidLayoutSettings);
        }

        primitives.AddRange(frameResult.Primitives);
        warnings.AddRange(frameResult.Warnings);

        // The delineator and label passes run here, not earlier, because §24 and the
        // §22/§23 label planners all bound their boxes by the *derived* chart bounds
        // the frame builder produces. Running them earlier would mean passing an
        // unverified chart rectangle back in, which is the R3.15 defect all over again.
        BuildDelineators(
            request,
            timeScale,
            plotBounds,
            frameResult.Geometry.ChartBounds,
            plotGlobalEntities,
            delineatorStyles,
            delineatorLabelPositions,
            primitives,
            warnings);

        BuildLabels(
            request,
            timeScale,
            plotBounds,
            frameResult.Geometry.ChartBounds,
            placements,
            styles,
            parentVisibleBounds,
            primitives,
            warnings);

        // §10's band spans the PLOT (ADR-0068 D1) and its label field needs the panel's
        // left edge. That edge is only known once the panel has been built, which is why
        // this pass moved after the panel rather than with the other lane passes.
        BuildSplitters(
            request,
            laneLayout,
            styles,
            framePanelBounds,
            plotBounds,
            laneParticipants,
            primitives,
            warnings);

        // The panel primitives were built before the frame so their bounds could feed
        // it; they are emitted here so the scene's primitive order stays
        // frame-then-panel.
        if (panelOutcome?.Result is { } built)
        {
            primitives.AddRange(built.Primitives);
        }

        SceneCreationOutcome scene = GanttScene.TryCreate(frameResult.Geometry.ChartBounds, plotBounds, primitives, warnings);
        return scene.Scene is { } sceneBuilt
            ? new SceneBuildOutcome(new SceneBuildResult(sceneBuilt, timeScale), null)
            : Refused(SceneBuilderRefusal.InvalidLayoutSettings);
    }

    /// <summary>
    /// Groups the delineators §24 requires and builds each group's line and labels.
    /// </summary>
    /// <remarks>
    /// A group is one date plus one resolved line style, because §24 draws the line
    /// once per resolved line style: two same-date rows sharing a style share a line,
    /// and two sharing a date but not a style get one line each. Grouping by date
    /// alone would make <c>DelineatorLayout</c> refuse the mixed group, and grouping
    /// by style alone would emit several lines for one date.
    /// <para>
    /// The grouping key is the resolved <see cref="SceneStyle"/> value, not its
    /// <c>StyleKey</c> name. Two rows can name the same style and still resolve to
    /// different line styles when one carries a per-row <c>StrokeColour</c> override
    /// (AGENTS.md: per-row fill/line/label overrides apply to the visible row).
    /// Grouping by name put those rows in one group, and <c>DelineatorLayout</c>
    /// then refused it as <c>InconsistentLineStyle</c> -- so two same-date lines
    /// with different override colours produced *no* line at all, each row silently
    /// lost rather than rendered. The key is the style value because
    /// <c>SceneStyle</c> is a record, so grouping compares resolved colours.
    /// </para>
    /// </remarks>
    private static void BuildDelineators(
        SceneBuildRequest request,
        TimeScale timeScale,
        RectD plotBounds,
        RectD chartBounds,
        List<GanttEvent> delineators,
        Dictionary<GanttRowId, SceneStyle> delineatorStyles,
        Dictionary<GanttRowId, GanttLabelPosition> delineatorLabelPositions,
        List<ScenePrimitive> primitives,
        List<SceneWarning> warnings)
    {
        // ADR-0038 D2: the delineator shares the plot-spanning shapes' vertical span,
        // so it extends to the closing line rather than stopping at the plot's own
        // bottom edge. Its LABEL corners stay against plotBounds -- extending that box
        // would drag every corner label down with it.
        //
        // ADR-0037 D1, applied here for the same reason it is applied to the bands:
        // the line's top is lifted into the header row so a body insert at the top
        // STRETCHES it rather than sliding it. Measured live 2026-10-04
        // (scripts/probe-delineator-top.ps1): unlifted, TopDelta +15.75 with
        // HeightDelta 0 and the anchor walking D2 -> D3; lifted 0.5pt, TopDelta 0
        // with HeightDelta +15.75 and the anchor holding at D1.
        //
        // THE TWO ARE DELIBERATELY INDEPENDENT, and that is the asymmetry this whole
        // mechanism exists to encode. The top lift is UNCONDITIONAL: it reaches into
        // an existing row, so it needs no reservation and works with no anchor row at
        // all. The bottom extension IS conditional on the anchor row, because only a
        // reserved row can create the cell anchor below the insert point it needs.
        // Tying the top to the anchor row would leave the line sliding again whenever
        // the anchor row is configured to zero -- the opposite of what that token is for.
        double? lineBottomPt = PlotSpanGeometry.HasAnchorRow(request.ChartAnchorRowHeightPt)
            ? PlotSpanGeometry.ClosingLineBottomPt(
                plotBounds.Bottom,
                request.ChartAnchorRowHeightPt,
                request.MajorBoundaryPt)
            : null;
        double lineTopPt = PlotSpanGeometry.LiftTopIntoHeader(
            plotBounds,
            request.PlotBandHeaderOverlapPt).Y;
        // Grouping is by (date, resolved style), and the members inside a group are
        // ordered by the stable row ID. The input is not ordered -- the R3.12
        // determinism contract is that a shuffled input produces a byte-identical
        // scene -- so using the first member in *input* order would make the group's
        // owning row depend on the caller's row order. Grouping preserves
        // first-appearance order, so an explicit order-by is required for
        // determinism, not just tidiness. The style is read straight from the map,
        // which is populated for every visible delineator above, so a missing entry
        // is impossible here rather than something to default around.
        foreach (IGrouping<(DateOnly Date, SceneStyle Style), GanttEvent> group in delineators
            .OrderBy(@event => @event.Id.Value, StringComparer.Ordinal)
            .GroupBy(@event => (@event.Start!.Value, delineatorStyles[@event.Id])))
        {
            // D1/D4: the line width comes from the resolved named style's
            // StandardOutlinePt when it is positive AND the style is
            // user-authored (a custom style that sets its own width).
            // Built-in styles follow the chart-wide DelineatorLinePt metric,
            // so the built-in DefaultDelineator path is unchanged. Zero means
            // "not set" on a user-authored style and falls back to the metric.
            DelineatorRequest[] requests =
            [
                .. group.Select(@event =>
                {
                    bool styleIsBuiltIn = GanttCatalogues.TryGetPreset(
                        delineatorStyles[@event.Id].StyleKey, out _);
                    return new DelineatorRequest(
                        @event,
                        delineatorStyles[@event.Id],
                        styleIsBuiltIn
                            ? request.DelineatorLinePt
                            : (delineatorStyles[@event.Id].OutlineWidthPt is { } resolvedWidth &&
                              resolvedWidth > 0
                                ? resolvedWidth
                                : request.DelineatorLinePt),
                        plotBounds,
                    chartBounds,
                    request.LabelGapPt,
                    request.Metrics!,
                    delineatorLabelPositions[@event.Id],
                    LineBottomPt: lineBottomPt,
                    LineTopPt: lineTopPt,
                    LabelStyle: delineatorStyles[@event.Id].TextColour is { } delineatorTextColour
                        && request.LabelStyle is { } labelStyle
                        ? labelStyle.WithTextColour(delineatorTextColour)
                        : request.LabelStyle,
                    DateFormat: request.DateFormat,
                    ShowDateLabels: request.ShowDateLabels
                    );
                }
            )];

            DelineatorGroupCreationOutcome groupOutcome = DelineatorLayout.TryBuildGroup(
                new DelineatorGroupRequest(requests, request.DelineatorStackGapPt),
                timeScale);
            if (groupOutcome.Result is not { } groupResult)
            {
                // The warning is owned by the group's first row, deterministically, so
                // a refused group is reported once rather than per member.
                warnings.Add(new SceneWarning(
                    SceneOwnerId.ForRow(group.First().Id),
                    "DelineatorGroupRefused",
                    "A same-date delineator group could not be laid out."));
                continue;
            }

            primitives.AddRange(groupResult.Primitives);
            warnings.AddRange(groupResult.Warnings);
        }
    }

    /// <summary>
    /// Plans the §22 description label and the §23 start/finish date labels, in that
    /// order, so a date label is planned against the description label already placed
    /// for its row.
    /// </summary>
    /// <remarks>
    /// <para>
    /// §23 requires a date label to avoid the row's own description label, and §22
    /// requires labels to avoid each other. Both are satisfied by one growing
    /// <c>occupants</c> list that every placed label joins, which is also the
    /// contract <see cref="DateLabelRequest.Occupants"/> documents. A label is
    /// registered as an occupant only once it is actually emitted, so a suppressed
    /// label reserves nothing.
    /// </para>
    /// <para>
    /// Rows are visited in §22 placement-priority order, not placement order: the
    /// guide makes a critical milestone's label outrank a planned activity's, so the
    /// higher-priority label must be offered its box first. Within one priority the
    /// placement order already encodes lane, stack, subtype, sort order, and stable
    /// ID, so a stable sort by priority alone preserves that tie-break.
    /// </para>
    /// </remarks>
    private static void BuildLabels(
        SceneBuildRequest request,
        TimeScale timeScale,
        RectD plotBounds,
        RectD chartBounds,
        LaneEventLayoutResult placements,
        IReadOnlyDictionary<GanttRowId, ResolvedEventStyle> styles,
        Dictionary<GanttRowId, RectD> parentVisibleBounds,
        List<ScenePrimitive> primitives,
        List<SceneWarning> warnings)
    {
        if (request.LabelStyle is not { } labelStyle)
        {
            return;
        }

        // §17's outside colour is the code-owned DefaultText token, not a second
        // literal here: the token table stays the single authority, exactly as
        // CataloguePresetStyle reads its preset rather than restating its colours.
        ColourHex? defaultText = GanttCatalogues
            .Colours.FirstOrDefault(token => token.Name == "DefaultText")
            is { } defaultTextToken
            && ColourHex.TryParse(defaultTextToken.HexValue, out ColourHex? parsed)
                ? parsed
                : null;

        LabelMetrics metrics = new(
            plotBounds,
            chartBounds,
            request.LabelGapPt,
            request.RowHeightPt);

        List<LabelOccupant> occupants = [];

        // OrderBy is a stable sort, so the placement order the lane layout already
        // fixed (lane, stack, subtype, sort order, stable ID) survives within one
        // §22 priority and the scene stays byte-identical across refreshes.
        foreach (LaneEventPlacement placement in placements.Placements
            .OrderBy(placement => LabelPlacementPriority.For(placement.Event.Type)))
        {
            GanttEvent @event = placement.Event;
            if (!parentVisibleBounds.TryGetValue(@event.Id, out RectD shapeBounds))
            {
                // No emitted bar or marker: there is nothing to label. A span wholly
                // outside the plot still needs no label, because its date is not shown
                // on the shape either.
                continue;
            }

            // Only occupants in the same lane (or stacked lane) constrain this row.
            // Different lanes must not block or shrink each other's labels. When lane
            // identity is unknown, fall back to vertical-band overlap to stay conservative.
            List<LabelOccupant> relevant = OccupantsForLane(occupants, placement.LaneOrder, shapeBounds);

            // The inside label carries the row's own resolved text colour, so a
            // delay event's label is DelayText over its red body. A row whose style
            // resolved no text colour keeps the caller's label style untouched
            // rather than being given a substitute: null means "unresolved", and
            // the adapter reads that as "leave the font alone".
            SceneStyle insideLabelStyle = styles.TryGetValue(@event.Id, out ResolvedEventStyle? rowStyle)
                && rowStyle.Style.TextColour is { } insideTextColour
                    ? labelStyle.WithTextColour(insideTextColour)
                    : labelStyle;

            // §17's outside colour. Supplied for every row, not only delays: the
            // planner applies it only to a delay label placed outside its body, so
            // a non-delay row's inside and outside styles are the same object and
            // the switch cannot fire for it.
            SceneStyle outsideLabelStyle = defaultText is { } outsideTextColour
                ? labelStyle.WithTextColour(outsideTextColour)
                : labelStyle;

            // The row's own description box is the ONE other-row-free obstruction a
            // date label must respect (owner ruling 2026-12-07). Captured here so
            // the date-label request can pass it without re-deriving which occupant
            // of the lane-filtered list belongs to this row.
            RectD? ownDescriptionBounds = null;

            LabelPlanCreationOutcome description = LabelPlanner.TryPlan(
                new LabelRequest(
                    @event,
                    @event.Description,
                    @event.LabelPosition ?? styles[@event.Id].LabelPosition,
                    shapeBounds,
                    insideLabelStyle,
                    request.Metrics!,
                    OutsideTextStyle: outsideLabelStyle,
                    LaneOrder: placement.LaneOrder,
                    StackIndex: placement.EffectiveStackIndex),
                metrics,
                relevant);
            if (description.Result is { } described)
            {
                warnings.AddRange(described.Warnings);
                if (described.Primitive is { } descriptionText && described.Bounds is { } descriptionBounds)
                {
                    primitives.Add(descriptionText);
                    ownDescriptionBounds = descriptionBounds;

                    // The lane and stack travel with the box, because ADR-0033 D2's
                    // exemption can only recognise a stack sibling from them. Recorded
                    // here rather than inferred later, so the identity is the one the
                    // placement actually used.
                    occupants.Add(
                        new LabelOccupant(
                            descriptionBounds,
                            placement.LaneOrder,
                            placement.EffectiveStackIndex));
                }
            }
            else if (description.Refusal is not null)
            {
                warnings.Add(new SceneWarning(
                    SceneOwnerId.ForRow(@event.Id),
                    "LabelRefused",
                    "The description label could not be placed."));
            }

            if (!request.ShowDateLabels)
            {
                continue;
            }

            // The full span is the event's own unclipped start-to-finish geometry, so
            // the builder can tell a bar the plot cut from a whole one. Deriving it
            // from the dates rather than the plot width is what makes that comparison
            // mean "clipped" instead of "narrower than the plot".
            // §23 anchors a date label beside the bar, so it must see the description
            // label just placed for this same row. The band is therefore recomputed
            // after that placement rather than reused: a band captured before the
            // description was added would not contain it, and the date label would be
            // planned as if the row had no description at all -- which is exactly the
            // collision §23 requires the occupants list to prevent.
            //
            // A §23 date label is anchored Left or Right of the bar and is never
            // placed inside a body, so it always takes the outside style. Passing
            // the inside style here would put a delay event's DelayText beside its
            // bar, where white-on-white is unreadable.
            // The row's date-label choice selects which of the two date labels
            // the scene plans.
            //
            // R5.18m (owner ruling 2026-11-13): a blank cell and a stored `Auto`
            // both resolve to the TYPE default, which is `None` for every
            // date-bearing type -- a bar shows no dates until the user asks for
            // them. `Auto` survives in the enum only so a workbook written when it
            // meant "both labels" keeps parsing, and `Both` is now the explicit
            // way to ask for both. None and the default clear both flags and the
            // builder plans an empty set: it succeeds with no primitives rather
            // than refusing, so such a row emits no date-label warning.
            (bool showStart, bool showFinish) = @event.DateLabelPosition switch
            {
                GanttDateLabelPosition.Both => (true, true),
                GanttDateLabelPosition.Start => (true, false),
                GanttDateLabelPosition.Finish => (false, true),
                GanttDateLabelPosition.None
                or GanttDateLabelPosition.Auto
                or null => (false, false),
                _ => throw new ArgumentOutOfRangeException(
                    nameof(request),
                    @event.DateLabelPosition,
                    "Undefined date-label choice."),
            };
            DateLabelOutcome dates = DateLabelBuilder.TryBuild(
                new DateLabelRequest(
                    @event,
                    shapeBounds,
                    FullBoundsOf(@event, timeScale, shapeBounds),
                    metrics,
                    request.Metrics!,
                    request.DateFormat,
                    outsideLabelStyle,
                    ShowStart: showStart,
                    ShowFinish: showFinish,
                    Occupants: OccupantsForDateLabel(
                        occupants,
                        ownDescriptionBounds,
                        placement.LaneOrder,
                        placement.EffectiveStackIndex),
                    LaneOrder: placement.LaneOrder,
                    StackIndex: placement.EffectiveStackIndex));
            if (dates.Result is not { } planned)
            {
                // A refused date label is a broken dependency, not a placement
                // decision: the overlay, milestone, and span passes all warn rather
                // than continuing, and dropping it silently here meant a row could
                // lose both date labels with nothing in the scene recording why.
                warnings.Add(new SceneWarning(
                    SceneOwnerId.ForRow(@event.Id),
                    "DateLabelRefused",
                    "The start or finish date label could not be placed."));
                continue;
            }

            primitives.AddRange(planned.Primitives);
            warnings.AddRange(planned.Warnings);
            foreach (SceneText dateLabel in planned.Primitives)
            {
                // Same identity as the description label above, for the same reason.
                occupants.Add(
                    new LabelOccupant(
                        dateLabel.TextBounds,
                        placement.LaneOrder,
                        placement.EffectiveStackIndex));
            }
        }
    }

    /// <summary>
    /// The axis-aligned rectangle that encloses a marker's points, used as the shape
    /// bounds a milestone's description label anchors to.
    /// </summary>
    /// <param name="points">The polygon's vertices; a milestone diamond is axis-aligned.</param>
    /// <returns>The enclosing rectangle.</returns>
    /// <remarks>
    /// A milestone is a diamond, so the enclosing rectangle is the diamond's own
    /// tip-to-tip box. The point list is non-empty by <see cref="ScenePolygon"/>'s
    /// own construction guard, so the seed needs no fallback.
    /// </remarks>
    private static RectD EnclosingBounds(IReadOnlyList<PointD> points)
    {
        double left = points[0].X;
        double top = points[0].Y;
        double right = left;
        double bottom = top;

        for (int i = 1; i < points.Count; i++)
        {
            PointD point = points[i];
            left = Math.Min(left, point.X);
            top = Math.Min(top, point.Y);
            right = Math.Max(right, point.X);
            bottom = Math.Max(bottom, point.Y);
        }

        return new RectD(left, top, right - left, bottom - top);
    }

    /// <summary>
    /// Selects occupants that can constrain a row's labels: same lane only when the
    /// row's lane is known, or a vertical-band overlap when it is not.
    /// </summary>
    /// <param name="occupants">Every label box placed so far.</param>
    /// <param name="laneOrder">The row's lane, when known.</param>
    /// <param name="band">The row's own shape bounds.</param>
    /// <returns>The relevant subset; the same list instance when all of them qualify.</returns>
    /// <remarks>
    /// A row with a known lane is constrained only by occupants in that same lane.
    /// An unknown-lane occupant that merely overlaps the row's vertical band is
    /// <b>not</b> included: label boxes are one row tall, so neighbouring lanes
    /// overlap vertically by construction, and including them let one lane's
    /// description or date label block another lane's - the cross-lane clash the
    /// contract forbids. The vertical-band fallback is kept only for a row whose
    /// own lane is unknown, where it is the only available signal.
    /// </remarks>
    private static List<LabelOccupant> OccupantsForLane(List<LabelOccupant> occupants, int? laneOrder, RectD band)
    {
        if (laneOrder is null)
        {
            return VerticalBand(occupants, band);
        }

        bool skipped = false;
        List<LabelOccupant>? relevant = null;
        for (int i = 0; i < occupants.Count; i++)
        {
            LabelOccupant occupant = occupants[i];
            if (occupant.LaneOrder != laneOrder)
            {
                skipped = true;
                continue;
            }

            relevant ??= [.. occupants.Take(i)];
            relevant.Add(occupant);
        }

        return relevant ?? (skipped ? [] : occupants);
    }

    /// <summary>
    /// Selects the boxes a date label may be blocked by: its own row's description
    /// and the stacked rows' labels, never another row's same-slot label.
    /// </summary>
    /// <param name="occupants">Every label box placed so far, in any lane.</param>
    /// <param name="ownDescriptionBounds">This row's own description box, when it was emitted.</param>
    /// <param name="laneOrder">The row's lane.</param>
    /// <param name="stackIndex">The row's visual slot.</param>
    /// <returns>The occupants the date-label planner may consult.</returns>
    /// <remarks>
    /// <para>
    /// Date labels answer to their OWN row only (owner ruling 2026-12-07): the
    /// description label keeps its precedence, and a row's start label still blocks
    /// its own finish label. Another row's label is not this row's clash, except
    /// for a stacked row - one in the same lane at a different slot - which stays
    /// listed so the ADR-0033 D2 treatment is unchanged.
    /// </para>
    /// <para>
    /// The rule exists because two projected children inherit ONE slot from their
    /// owner (see <see cref="LaneLayoutBuilder"/>), so their labels shared a
    /// lane and a slot without being stack siblings: the first row's start label
    /// closed the second row's left gap to the label gap, and the second date was
    /// suppressed although the plot beside it was empty. Those are different rows'
    /// labels, not a collision inside one row.
    /// </para>
    /// </remarks>
    private static List<LabelOccupant> OccupantsForDateLabel(
        List<LabelOccupant> occupants,
        RectD? ownDescriptionBounds,
        int laneOrder,
        int stackIndex)
    {
        List<LabelOccupant> relevant = [];

        if (ownDescriptionBounds is { } own)
        {
            relevant.Add(new LabelOccupant(own, laneOrder, stackIndex));
        }

        foreach (LabelOccupant occupant in occupants)
        {
            if (occupant.IsStackSiblingOf(laneOrder, stackIndex))
            {
                relevant.Add(occupant);
            }
        }

        return relevant;
    }

    /// <summary>
    /// Selects the occupants whose vertical range overlaps a row's band, which are
    /// the only ones whose horizontal space the row's labels compete for.
    /// </summary>
    /// <param name="occupants">Every label box placed so far, in any lane.</param>
    /// <param name="band">The row's own shape bounds.</param>
    /// <returns>The overlapping subset; the same list instance when all of them do.</returns>
    private static List<LabelOccupant> VerticalBand(List<LabelOccupant> occupants, RectD band)
    {
        // `skipped` is tracked separately from `relevant`: when the *first* occupant
        // is filtered out there is nothing to copy yet, so a null `relevant` alone
        // would mean "keep everything" and silently return the unfiltered list.
        bool skipped = false;
        List<LabelOccupant>? relevant = null;
        for (int i = 0; i < occupants.Count; i++)
        {
            LabelOccupant occupant = occupants[i];
            if (occupant.Bounds.Bottom <= band.Top + GeometryMath.Epsilon
                || occupant.Bounds.Top >= band.Bottom - GeometryMath.Epsilon)
            {
                skipped = true;
                continue;
            }

            relevant ??= [.. occupants.Take(i)];
            relevant.Add(occupant);
        }

        return relevant ?? (skipped ? [] : occupants);
    }

    /// <summary>
    /// Reconstructs an entity's unclipped horizontal extent from its own dates, so
    /// §23's clipped-date rule fires only on a bar the plot actually cut.
    /// </summary>
    /// <param name="event">The validated event supplying the dates.</param>
    /// <param name="timeScale">The scale every date-to-X mapping came from.</param>
    /// <param name="visible">The bar's post-plot-clip bounds.</param>
    /// <returns>
    /// The unclipped bounds: the same vertical extent, spanning the event's own
    /// start-to-finish geometry. An entity the plot did not clip gets bounds equal
    /// to <paramref name="visible"/>, so it is never reported as clipped.
    /// </returns>
    /// <remarks>
    /// The previous form returned the whole plot width, which made every bar
    /// narrower than the plot compare unequal to its "full" bounds and therefore
    /// read as clipped -- so almost every date label took §23's never-suppress
    /// fallback instead of being planned. Deriving the extent from the dates is
    /// what makes the comparison mean "the plot cut this bar".
    /// </remarks>
    private static RectD FullBoundsOf(GanttEvent @event, TimeScale timeScale, RectD visible)
    {
        // The unclipped geometry is the time scale's own linear mapping applied
        // without its range test, so a date outside the plot range extrapolates to
        // the X it would occupy rather than collapsing onto the plot edge. Collapsing
        // is what made a clipped bar compare equal to its own full bounds.
        //
        // A point event (milestone, delineator) has no span, so its full width is zero
        // and the plot can never have shortened it: it is never reported as clipped.
        //
        // Both dates are required, and the missing-Finish case must return `visible`
        // rather than a zero-width rectangle. `DateLabelBuilder` refuses a
        // non-positive `FullBounds` outright, so a Start-only event that reached it
        // with a constructed zero-width bound was refused and its date label dropped
        // rather than planned. A point event has nothing the plot can shorten, so
        // `visible` is both the truthful and the usable answer.
        if (@event.Start is not { } start || @event.Finish is not { } finish)
        {
            return visible;
        }

        double left = timeScale.PlotLeftPt
            + ((start.DayNumber - timeScale.PlotStart.DayNumber) * timeScale.DayWidth);
        double width = (finish.DayNumber - start.DayNumber + 1) * timeScale.DayWidth;

        return new RectD(left, visible.Y, Math.Max(0, width), visible.Height);
    }

    private static bool TryResolveStyle(
        GanttStyleRegistry registry,
        GanttEvent @event,
        out ResolvedEventStyle? resolved)
    {
        if (!GanttStyleResolver.TryResolve(
                @event.Type,
                registry,
                @event.StyleKey,
                @event.FillColour,
                @event.StrokeColour,
                null,
                @event.LabelPosition,
                out GanttResolvedStyle? style,
                out _)
            || style is null)
        {
            resolved = null;
            return false;
        }

        // The resolved height comes from the catalogue definition rather than the
        // style key alone: a capability-only definition has no formatting, and
        // using it would contribute a zero-height lane that silently hides content.
        //
        // When the registry carries no formatting definition for the resolved
        // style key, the code-owned preset is the authority for that key's
        // metrics. This is the case the resolver's own preset fallback produces
        // (a style-key row whose user-created style was deleted), and reading
        // the height from the registry alone would leave it at zero -- a
        // degenerate bar that draws nothing and can be refused mid-refresh.
        // The preset is the same token authority the workbook's own row was
        // written from, so both sources agree.
        bool hasDefinition = registry.TryGet(style.StyleKey, out GanttStyleDefinition? definition)
            && definition is { HasFormatting: true };

        // One question, asked once: a style key that names a code-owned preset is a
        // BUILT-IN style, and a built-in style never lets a user override its height
        // or milestone size. This used to be probed three times -- once for the
        // formatting lookup and twice more below -- so a change to the rule could
        // reach one probe and miss the other two.
        bool isBuiltIn = GanttCatalogues.TryGetPreset(style.StyleKey, out GanttStylePreset? preset);

        // The bar height. A USER-AUTHORED style may set its own height, and
        // that value is honoured when it is positive -- exactly as the
        // milestone size honours a user style's own size below. A BUILT-IN
        // style always follows the code-owned value its registry entry
        // carries, so the built-in rows stay protected and nothing about
        // them changes.
        //
        // A user style that names no height of its own carries a zero, which
        // is the style contract's "not applicable to this entity kind"
        // value: a style used by a milestone carries a zero bar height, and
        // one used by an activity carries a zero milestone size. So the
        // zero falls back to the height the row's OWN default style carries
        // -- what the row would render at with no custom style at all. It
        // is deliberately not a constant: a milestone's default style
        // carries a zero bar height too, and a constant here would give
        // every milestone a bar it does not have.
        double heightPt;
        if (!hasDefinition)
        {
            // Capability-only definition, or no registry entry: the catalogue preset
            // is the authority for this key's metrics.
            heightPt = preset?.ActivityHeightPt ?? 0;
        }
        else if (isBuiltIn)
        {
            // A built-in style always follows the code-owned value its registry entry
            // carries, so the chart knob stays live and the built-in rows stay protected.
            heightPt = definition!.ActivityHeightPt;
        }
        else
        {
            // A user style that names its own height is honoured; one that names none
            // falls back to the height the row's OWN default style carries.
            heightPt = definition!.ActivityHeightPt > 0
                ? definition.ActivityHeightPt
                : DefaultHeightFor(@event.Type);
        }

        // The hatch pattern, the standard outline width, and the stroke dash
        // are resolved style tokens, not renderer choices: the guide requires a
        // renderer's output to match the scene, so a hatch or a dash the scene
        // drops can never be drawn. All three come from the same resolved
        // definition as the height, and stay at their defaults for a
        // capability-only definition that supplied no formatting.
        // The milestone diamond size. The chart-wide MilestoneSizePt metric is
        // the default, and a USER-AUTHORED style may override it with its own
        // size; zero means "use the chart-wide size". A built-in style always
        // follows the chart metric, so the chart knob stays live for it: the
        // built-in rows carry the catalogue's token default, not a live
        // value, so honouring them here would shadow the metric.
        double milestoneSizePt = 0;
        if (hasDefinition
            && definition!.MilestoneSizePt > 0
            && !isBuiltIn)
        {
            milestoneSizePt = definition.MilestoneSizePt;
        }

        // A hatched shape carries a pattern background too (ADR-0077): the resolved
        // style's own background, or white when it names none. A solid style has no
        // background, so both renderers draw one colour only.
        GanttHatchPattern hatch = hasDefinition
            ? definition!.HatchPattern ?? GanttHatchPattern.None
            : preset?.HatchPattern ?? GanttHatchPattern.None;
        ColourHex? hatchBackground = hatch == GanttHatchPattern.None
            ? null
            : style.HatchBackgroundColour ?? _hatchBackgroundWhite;

        resolved = new ResolvedEventStyle(
            new SceneStyle(
                style.StyleKey,
                style.FillColour,
                style.StrokeColour,
                hasDefinition ? definition!.StandardOutlinePt : preset?.StandardOutlinePt,
                hatch,
                textColour: style.TextColour,
                strokeDash: hasDefinition
                    ? definition!.StrokeDash ?? GanttStrokeDash.Solid
                    : preset?.StrokeDash ?? GanttStrokeDash.Solid,
                hatchBackgroundColour: hatchBackground),
            heightPt,
            milestoneSizePt);
        return true;
    }

    /// <summary>
    /// The bar height a row type carries when no style of its own names one.
    /// </summary>
    /// <param name="type">The row's entity type.</param>
    /// <returns>The height the type's code-owned default style carries, in points.</returns>
    /// <remarks>
    /// <para>
    /// This is the fallback for a user-authored style that named no bar height
    /// of its own, and for a built-in style whose registry entry carries none.
    /// It reads the type's DEFAULT style rather than a constant, because the
    /// bar height is not one number for every kind: a milestone's default
    /// style carries a zero bar height (a milestone is a diamond, not a bar),
    /// while an activity's carries the code-owned bar height. A constant here
    /// would give every milestone a bar it does not have.
    /// </para>
    /// <para>
    /// A type with no default style in the catalogue contributes nothing, so
    /// the height stays zero rather than being invented.
    /// </para>
    /// </remarks>
    private static double DefaultHeightFor(GanttEntityType type)
    {
        EntityTypeDefinition? definition = EntityTypeCatalog.GetDefinition(type);

        return definition is not null
            && GanttCatalogues.TryGetPreset(definition.DefaultStyleKey, out GanttStylePreset? preset)
            && preset is not null
                ? preset.ActivityHeightPt
                : 0;
    }

    /// <summary>
    /// The one catalogue fallback style for a row type with no named style.
    /// </summary>
    /// <param name="styleKey">The type's code-owned default style key.</param>
    /// <returns>The preset's resolved fill and stroke, as a scene style.</returns>
    /// <remarks>
    /// A <c>Delineator</c>, <c>Splitter</c>, and <c>Spacer</c> have no named style in
    /// the workbook registry, and <see cref="GanttStyleResolver"/> deliberately refuses
    /// a blank key rather than guessing, so these rows can only be styled from the
    /// code-owned preset. Restating a colour here would make the token table and this
    /// method two sources of truth, and a change to the token would silently not reach
    /// the scene. Reading the preset keeps the token table authoritative and is what
    /// makes a registry that supplies its own style and this fallback agree.
    /// </remarks>
    private static SceneStyle CataloguePresetStyle(string styleKey) =>
        CataloguePresetStyle(GanttCatalogues.GetPreset(styleKey));

    private static SceneStyle CataloguePresetStyle(GanttStylePreset preset) =>
        new(
            preset.StyleKey,
            string.IsNullOrEmpty(preset.FillColour) ? null : ColourHex.Parse(preset.FillColour),
            string.IsNullOrEmpty(preset.StrokeColour) ? null : ColourHex.Parse(preset.StrokeColour),
            textColour: string.IsNullOrEmpty(preset.TextColour) ? null : ColourHex.Parse(preset.TextColour));

    /// <summary>
    /// Builds the §10 splitter band and its labels for every splitter lane.
    /// </summary>
    /// <param name="request">The build request, supplying the label style.</param>
    /// <param name="laneLayout">The lane layout, whose fixed lanes are the input.</param>
    /// <param name="styles">The resolved style per row, read for the splitter rows.</param>
    /// <param name="panelBounds">The data panel bounds; its left edge is the label field.</param>
    /// <param name="plotBounds">The plot rectangle; the band spans its left to right edge.</param>
    /// <param name="laneParticipants">The lane participants, read for the Splitter rows.</param>
    /// <param name="primitives">The primitive list to append to.</param>
    /// <param name="warnings">The scene warnings to append to.</param>
    /// <remarks>
    /// A Spacer contributes no primitive at all (§11: "no foreground fill, border, or
    /// label"), so only <c>IsSplitter</c> lanes reach the builder. A refusal is warned
    /// rather than returned, matching the span, overlay, milestone, and delineator
    /// passes: one unbuildable row must not silently remove the whole chart.
    /// </remarks>
    private static void BuildSplitters(
        SceneBuildRequest request,
        LaneLayoutResult laneLayout,
        IReadOnlyDictionary<GanttRowId, ResolvedEventStyle> styles,
        RectD panelBounds,
        RectD plotBounds,
        IReadOnlyList<GanttEvent> laneParticipants,
        List<ScenePrimitive> primitives,
        List<SceneWarning> warnings)
    {
        Dictionary<GanttRowId, GanttEvent> byId = laneParticipants.ToDictionary(@event => @event.Id);

        foreach (LaneGeometry lane in laneLayout.Lanes)
        {
            if (!lane.IsSplitter)
            {
                continue;
            }

            foreach (GanttRowId id in lane.EventIds)
            {
                if (!byId.TryGetValue(id, out GanttEvent? @event) || !styles.TryGetValue(id, out ResolvedEventStyle? style))
                {
                    continue;
                }

                // §10 is a fill only (owner ruling 2026-11-27), so this pass supplies no
                // border style or width.
                // The row's blank position means "the type's default", and the default is
                // owned by the type's own preset (R5.18l). Writing a literal here was a
                // second authority: it kept asking for `DataPanelLeft` after the catalogue
                // stopped offering it, and the builder refused every splitter band.
                string defaultStyleKey =
                    EntityTypeCatalog.GetDefinition(GanttEntityType.Splitter)!.DefaultStyleKey;
                GanttLabelPosition position = @event.LabelPosition
                    ?? GanttCatalogues.GetPreset(defaultStyleKey).DefaultLabelPosition;
                // The lane layout is lane-relative — it starts at y=0 for the first
                // lane — so the plot top is added here, exactly once, the same way
                // BuildSpans offsets a slot centre. Without it the band would sit in
                // the header bands and its label would fall outside the chart.
                LaneGeometry chartLane = lane with { Top = lane.Top + plotBounds.Top };
                SplitterCreationOutcome built = SplitterBuilder.TryBuild(
                    new SplitterRequest(
                        @event,
                        style.Style,
                        chartLane,
                        panelBounds.X,
                        plotBounds,
                        request.LabelStyle,
                        request.Metrics!,
                        position));

                if (built.Result is not { } result)
                {
                    warnings.Add(
                        new SceneWarning(
                            SceneOwnerId.ForRow(id),
                            "SplitterRefused",
                            $"The §10 splitter band could not be built ({built.Refusal})."));
                    continue;
                }

                primitives.AddRange(result.Primitives);
            }
        }
    }

    private static SceneBuildOutcome Refused(SceneBuilderRefusal refusal) => new(null, refusal);
}
