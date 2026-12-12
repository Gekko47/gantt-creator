using GanttCreator.Core;
using GanttCreator.Core.Scene;

namespace GanttCreator.Office;

public partial class ExcelSceneBuildRequestFactory
{
    /// <summary>
    /// Assembles the request once every decision has been resolved.
    /// </summary>
    private static SceneBuildRequest BuildRequest(
        IReadOnlyList<GanttEvent> events,
        GanttStyleRegistry registry,
        SizePreset preset,
        PanelCellGrid measuredGrid,
        PlotGeometryOutcome geometry,
        DateOnly plotStart,
        DateOnly plotFinish,
        GanttTimeScale scale,
        GanttPeriodLabelFormat periodFormat,
        GanttDateDisplayFormat dateFormat,
        IReadOnlyDictionary<string, string> settings,
        ChartPaddingPt padding,
        ITextMetrics metrics,
        LaneLayoutMetrics laneMetrics,
        IReadOnlyDictionary<string, double> themedMetrics,
        bool anchorLanesToRows,
        SceneCompositionProfile profile,
        bool allowEmptyEvents) =>
        new()
        {
            Events = events,
            Registry = registry,
            Metrics = metrics,
            LaneMetrics = laneMetrics,
            FrameTheme = FrameTheme(settings, themedMetrics),
            Preset = preset,
            Grid = measuredGrid,
            PlotBounds = geometry.Geometry!.PlotBounds,

            // ADR-0034 D1: a lane is anchored to the measured row it renders on, so a body
            // row that owns no lane (a Delineator, a projected child) leaves its own band
            // empty rather than pulling every later lane up one row. Every composition that
            // draws the data panel anchors (owner ruling 2026-11-19), because it reproduces
            // the sheet row for row; only a panel-less composition keeps the R3.4 stacking.
            // Set here, in code, for the same reason the profile is: a caller who forgot it
            // would get silently stacked lanes, which is the reported defect.
            AnchorLanesToRows = anchorLanesToRows,

            // The profile is chosen in code (D4): LiveExcel for a refresh, EditableExport
            // for the export assembly. The panel stays null because the worksheet's own
            // cells are the live panel (SceneBuilder refuses a live request that supplies
            // one), and the export's panel is supplied by ExportBoundsResolver's
            // selection rule.
            Profile = profile,
            AllowEmptyEvents = allowEmptyEvents,
            Panel = null,

            PlotStart = plotStart,
            PlotFinish = plotFinish,
            Scale = scale,
            PeriodLabelFormat = periodFormat,
            DateFormat = dateFormat,
            Title = ReadString(settings, "ChartTitle"),
            AlternateBanding = ReadBool(settings, "AlternateBanding", fallback: true),
            YearBandHeightPt = themedMetrics.GetValueOrDefault(
                _yearBandToken, GanttCatalogues.MetricDefault(_yearBandToken)),
            PeriodBandHeightPt = themedMetrics.GetValueOrDefault(
                _periodBandToken, GanttCatalogues.MetricDefault(_periodBandToken)),
            TitleBandHeightPt = themedMetrics.GetValueOrDefault(
                _titleBandToken, GanttCatalogues.MetricDefault(_titleBandToken)),
            ChartPadding = padding,

            // ADR-0032 D2: the date-label text style. `SceneBuilder` skips the WHOLE
            // date-label pass when this is null, and it did skip it: the factory never
            // assigned it, so every activity bar rendered with no start or finish
            // date while a delineator label - which is built on a different path with
            // its own metrics - still appeared. That asymmetry is the exact shape of
            // the report ("only delineator labels generate"), and the skip is a bare
            // `return`, not a warning, so nothing in the scene recorded it.
            //
            // The style is the code-owned DefaultText token, exactly as the export
            // composition resolves its outside-label colour: the token table stays
            // the single authority for a colour rather than a literal here.
            //
            // The token is the label's TEXT colour, never its fill. It was written
            // as `fillColour: ColourHex.Parse("#000000")`, and `OfficeStyleMapper`
            // reports a TextBox as carrying a fill, so every description and date
            // label reached the host with an opaque black rectangle and default black
            // text on top of it. The comment above already said "DefaultText token",
            // so the intent was the text colour all along; only the named argument was
            // wrong. A label has no fill and no stroke - owner ruling - so both are
            // left null rather than defaulted to white.
            //
            // The font family and size are NOT optional here. They previously were,
            // and that was a silent mismatch: the scene MEASURED this label at the
            // 8pt Aptos advances in AptosTextMetrics while the request carried no
            // fontSizePt, so ExcelShapeWriter's `if (request.FontSizePt is { } size)`
            // never ran, the host rendered its own default face and size, and the box
            // the planner sized from the measurement could not contain the text the
            // host drew. Both values now come from the catalogue token that also
            // sizes the measuring seam, so the two cannot drift apart again.
            LabelStyle = new SceneStyle(
                "DefaultText",
                textColour: ResolveDefaultTextColour(),
                fontFamily: GanttCatalogues.LabelFontFamily,
                fontSizePt: GanttCatalogues.LabelBodyFontSizePt),

            // ADR-0038 D1: the MEASURED anchor row, not the token. The scene needs the
            // height the row actually has to place the closing line on a real row
            // boundary; a user who dragged the anchor row would otherwise get a line
            // floating between rows. The token remains the authority for what the row
            // SHOULD be -- the row-height normaliser restores it -- exactly as the
            // padding rows are read here.
            ChartAnchorRowHeightPt = measuredGrid.AnchorRowHeightPt,

            MinimumHeaderLabelWidthPt = themedMetrics.GetValueOrDefault(
                _minHeaderLabelWidthToken, GanttCatalogues.MetricDefault(_minHeaderLabelWidthToken)),

            // The period labels are judged against a fixed reference plot width, not the
            // measured one, so hiding a column cannot create or delete all nine of them
            // (ADR-0041 amendment). The token is the user's density control: a wider
            // reference means fewer, roomier labels.
            PeriodLabelReferencePlotWidthPt = themedMetrics.GetValueOrDefault(
                _periodLabelReferenceWidthToken, GanttCatalogues.MetricDefault(_periodLabelReferenceWidthToken)),
            MajorBoundaryPt = themedMetrics.GetValueOrDefault(
                _majorBoundaryToken, GanttCatalogues.MetricDefault(_majorBoundaryToken)),
            MilestoneSizePt = themedMetrics.GetValueOrDefault(
                _milestoneSizeToken, GanttCatalogues.MetricDefault(_milestoneSizeToken)),
            DelineatorLinePt = themedMetrics.GetValueOrDefault(
                _delineatorLineToken, GanttCatalogues.MetricDefault(_delineatorLineToken)),
            DelineatorStackGapPt = themedMetrics.GetValueOrDefault(
                _stackGapToken, GanttCatalogues.MetricDefault(_stackGapToken)),
            LabelGapPt = themedMetrics.GetValueOrDefault(
                _labelGapToken, GanttCatalogues.MetricDefault(_labelGapToken)),
            RowHeightPt = themedMetrics.GetValueOrDefault(
                _rowHeightToken, GanttCatalogues.MetricDefault(_rowHeightToken)),
        };

    /// <summary>
    /// Resolves the code-owned <c>DefaultText</c> colour token, or
    /// <see langword="null"/> when the catalogue does not publish it.
    /// </summary>
    /// <returns>The parsed token colour, or <see langword="null"/>.</returns>
    /// <remarks>
    /// <para>
    /// The token table is the single authority for the colour; this type must not
    /// restate <c>#000000</c> as a literal. A missing or unparseable token resolves
    /// to <see langword="null"/>, which reaches the host as "leave the font alone"
    /// rather than as a substituted colour.
    /// </para>
    /// <para>
    /// This mirrors the outside-label lookup <c>SceneBuilder</c> performs for
    /// section 17, so both paths resolve the same token the same way and cannot
    /// disagree about what "default text" means.
    /// </para>
    /// </remarks>
    private static ColourHex? ResolveDefaultTextColour() =>
        GanttCatalogues.Colours.FirstOrDefault(token => token.Name == "DefaultText")
            is { } defaultTextToken
            && ColourHex.TryParse(defaultTextToken.HexValue, out ColourHex? parsed)
                ? parsed
                : null;

    /// <summary>
    /// The frame and band styles, which the scene requires to be non-null on every
    /// member.
    /// </summary>
    /// <remarks>
    /// <para>
    /// The colours come from the workbook's chart-chrome settings, so the chart's
    /// frame, bands, grid, and headers are the user's to change (R5.6a). The
    /// widths come from the themed grid metrics, so the "Grid line width" and
    /// "Major boundary width" controls reach the render: they previously named
    /// metrics that nothing consumed, because the widths were literals here.
    /// </para>
    /// <para>
    /// A malformed stored colour falls back to the approved token value rather
    /// than throwing: the reader refuses a malformed colour before the scene is
    /// built, so this path is only reached by a caller that bypassed the
    /// reader, and an unstyled chart is worse than the approved default. The
    /// scene builder still refuses a null member rather than defaulting one, so
    /// a missing theme is a typed refusal at composition time instead of an
    /// unstyled chart.
    /// </para>
    /// </remarks>
    /// <param name="settings">The workbook's settings map.</param>
    /// <param name="themedMetrics">The workbook's themed metric values.</param>
    /// <returns>The frame theme.</returns>
    private static FrameBandsTheme FrameTheme(
        IReadOnlyDictionary<string, string> settings,
        IReadOnlyDictionary<string, double> themedMetrics)
    {
        double majorGridWidth = themedMetrics.GetValueOrDefault(
            _majorBoundaryToken, GanttCatalogues.MetricDefault(_majorBoundaryToken));

        return new(
            Background: new SceneStyle(
                "Background",
                fillColour: ChromeColour(settings, GanttChartChromeRole.Background)),
            AlternateBand: new SceneStyle(
                "AlternateBand",
                fillColour: ChromeColour(settings, GanttChartChromeRole.AlternateBand)),
            MajorGrid: new SceneStyle(
                "MajorGrid",
                strokeColour: ChromeColour(settings, GanttChartChromeRole.MajorGrid),
                outlineWidthPt: majorGridWidth),
            YearHeader: new SceneStyle(
                "YearHeader",
                fillColour: ChromeColour(settings, GanttChartChromeRole.YearHeader),
                textColour: ColourHex.Parse("#000000"),
                fontSizePt: 10,
                bold: true),
            PeriodHeader: new SceneStyle(
                "PeriodHeader",
                fillColour: ChromeColour(settings, GanttChartChromeRole.PeriodHeader),
                textColour: ColourHex.Parse("#000000"),
                fontSizePt: 9),
            Title: new SceneStyle(
                "Title",
                textColour: ColourHex.Parse("#000000"),
                fontSizePt: 12,
                bold: true));
    }

    /// <summary>
    /// Reads one chart-chrome colour from the workbook's settings, falling back
    /// to the approved token value when the key is absent or malformed.
    /// </summary>
    /// <param name="settings">The workbook's settings map.</param>
    /// <param name="role">The chrome role.</param>
    /// <returns>The resolved colour.</returns>
    private static ColourHex ChromeColour(
        IReadOnlyDictionary<string, string> settings,
        GanttChartChromeRole role)
    {
        string key = GanttChartChrome.SettingKeyFor(role);
#pragma warning disable IDE0046 // The short-circuit is the point: the value is only read when the key is present.
        if (settings.TryGetValue(key, out string? stored)
            && ColourHex.TryParse(stored, out ColourHex? parsed)
            && parsed is not null)
        {
            return parsed;
        }
#pragma warning restore IDE0046

        return ColourHex.Parse(GanttChartChrome.DefaultHexFor(role));
    }
}
