namespace GanttCreator.Core.Scene;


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

    /// <summary>Attempts to build a complete scene from validated events and measured geometry.</summary>
    /// <param name="request">The typed build request.</param>
    /// <returns>A typed result or refusal.</returns>
    public static SceneBuildOutcome TryBuild(SceneBuildRequest? request)
    {
        if (request is null)
        {
            return SceneBuilderPhases.Refused(SceneBuilderRefusal.NullRequest);
        }

        // The order is fixed: the panel-first rule is documented on ValidateRequest.
        if (SceneBuilderPhases.ValidateRequest(request) is { } refusal)
        {
            return SceneBuilderPhases.Refused(refusal);
        }

        // The plot bounds are the only caller-supplied rectangle. The panel's bounds
        // are derived by PanelBuilder (D-B1), so there is no second measurement of the
        // panel for the frame to disagree with.
        if (request.PlotBounds is not { } plotBounds)
        {
            return SceneBuilderPhases.Refused(SceneBuilderRefusal.NullBounds);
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
            return SceneBuilderPhases.Refused(SceneBuilderRefusal.InvalidPlotRange);
        }

        if (request.LaneMetrics is not { } laneMetrics)
        {
            return SceneBuilderPhases.Refused(SceneBuilderRefusal.InvalidLayoutSettings);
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
            return SceneBuilderPhases.Refused(SceneBuilderRefusal.EmptyEvents);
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
            return SceneBuilderPhases.Refused(SceneBuilderRefusal.UnresolvableProjection);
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
                SceneBuilderPhases.TryResolveStyle(request.Registry, @event, out ResolvedEventStyle? resolved) && resolved is not null;
            delineatorStyles[@event.Id] = delineatorResolved
                ? resolved!.Style
                : SceneBuilderPhases.CataloguePresetStyle(defaultDelineator);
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
            if (SceneBuilderPhases.TryResolveStyle(request.Registry, @event, out ResolvedEventStyle? resolved) && resolved is not null)
            {
                style = resolved.Style;
            }
            else if (LaneOrdering.OwnsItsOwnLane(@event))
            {
                style = SceneBuilderPhases.CataloguePresetStyle(
                    EntityTypeCatalog.GetDefinition(@event.Type)!.DefaultStyleKey);
            }
            else
            {
                return SceneBuilderPhases.Refused(SceneBuilderRefusal.UnresolvableStyle);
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
                return SceneBuilderPhases.Refused(SceneBuilderRefusal.InvalidLayoutSettings);
            }

            rowAnchors = LaneRowAnchorResolver.TryResolve(laneInputs, request.Events, anchorGrid);
            if (!rowAnchors.Succeeded)
            {
                return SceneBuilderPhases.Refused(SceneBuilderRefusal.UnresolvableLaneAnchor);
            }
        }

        if (LaneLayoutBuilder.TryBuild(laneInputs, laneMetrics, rowAnchors).Layout is not { } laneLayout)
        {
            return SceneBuilderPhases.Refused(SceneBuilderRefusal.InvalidLayoutSettings);
        }

        if (LaneEventLayout.TryBuild(laneInputs, laneLayout).Result is not { } placements)
        {
            return SceneBuilderPhases.Refused(SceneBuilderRefusal.InvalidLayoutSettings);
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
        SceneBuilderPhases.BuildSpans(placements, styles, timeScale, plotBounds, primitives, warnings, parentVisibleBounds);
        SceneBuilderPhases.BuildOverlaysAndMilestones(request, placements, styles, timeScale, plotBounds, parentVisibleBounds, primitives, warnings);
        return SceneBuilderPhases.BuildFramePanelAndScene(request, timeScale, plotBounds, laneLayout, placements, laneParticipants, plotGlobalEntities, delineatorStyles, delineatorLabelPositions, styles, parentVisibleBounds, primitives, warnings);
    }
}
