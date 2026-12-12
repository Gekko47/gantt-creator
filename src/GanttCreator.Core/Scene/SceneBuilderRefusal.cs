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
