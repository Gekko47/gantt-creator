using GanttCreator.Core;
using GanttCreator.Core.Scene;

namespace GanttCreator.Office;

/// <summary>
/// The live <see cref="ISceneBuildRequestFactory"/>: it turns validated events, the
/// effective settings map, the style registry, and the measured live panel grid into
/// the <see cref="SceneBuildRequest"/> the scene builder consumes (R4.8A D5).
/// </summary>
/// <remarks>
/// <para>
/// <b>Every scene input is decided here.</b> The size preset, the plot bounds, the
/// plot date range, the time scale, the row-height tokens, the composition profile,
/// and the frame/band and panel themes are all resolved in this one type. That is the
/// point of D5: a second place computing any of them would be a second authority,
/// and the two would disagree at some margin that presents as a layout bug.
/// </para>
/// <para>
/// <b>Plot bounds come from <see cref="PlotGeometryResolver"/> and nowhere else.</b>
/// This type does not perform the subtraction itself. That is enforced by
/// <c>PlotGeometryAuthorityTests</c>, which fails if the D2 subtraction appears in
/// any other production file — and this is the one production caller it permits.
/// </para>
/// <para>
/// <b>Each mode's composition profile is fixed here, in code, not by a caller
/// remembering.</b> <see cref="Create"/> pins
/// <see cref="SceneCompositionProfile.LiveExcel"/>: a live refresh's destination is the
/// worksheet, whose own cells are the data panel, and <c>SceneBuilder</c> refuses a live
/// request carrying a panel, so that is enforced rather than merely intended.
/// <see cref="CreateExport"/> pins <see cref="SceneCompositionProfile.EditableExport"/>
/// and leaves the panel to <see cref="ExportBoundsResolver"/>'s selection rule.
/// </para>
/// <para>
/// Pure over its inputs and free of Excel: it reads no COM proxy, so a test supplies
/// four values and asserts the exact request produced.
/// </para>
/// </remarks>
public partial class ExcelSceneBuildRequestFactory(ITextMetrics? metrics = null) : ISceneBuildRequestFactory
{
    /// <summary>
    /// The columns the live panel measures, in panel order.
    /// </summary>
    /// <remarks>
    /// <para>
    /// The live sheet's real cells <em>are</em> the data panel, so the measured grid
    /// exists to position the chart against them, not to reproduce them.
    /// </para>
    /// <para>
    /// <b>Derived from the schema's own visibility classification, never a
    /// hand-written list.</b> This list was the literal <c>["Id", "Type",
    /// "Description"]</c>, and <c>Id</c> is an <c>EngineHidden</c> column. Step 4 of
    /// the refresh hides it before this measurement runs, Excel reports a hidden
    /// column's <c>Range.Width</c> as <c>0</c>, <c>PanelCellGrid.TryCreate</c> refused
    /// that as a non-positive width, and every live refresh died at
    /// <c>MeasurementRefused</c> with "The worksheet columns could not be measured."
    /// The refusal was correct; the input was not. The
    /// <c>PanelGridMeasurementIntegrationTests</c> suite had already recorded the trap
    /// in a comment and worked around it by measuring
    /// <c>Columns.First(c =&gt; !c.IsHidden)</c>, which is why CI was green and the
    /// product was not.
    /// </para>
    /// <para>
    /// <b>Why every visible column, not a chosen few.</b> Entity guide section 3
    /// requires the panel's right edge to touch the plot's left edge without overlap
    /// or gap, and <see cref="PlotGeometryResolver"/> places the plot at the measured
    /// panel right edge plus the anchor inset. Measuring only the label columns would
    /// therefore draw the plot on top of the still-visible <c>Start</c>,
    /// <c>Finish</c>, and <c>Duration</c> columns. The measured width is the table's
    /// real visible width, so it is derived from
    /// <see cref="GanttTableSchema.Default"/> rather than restated here.
    /// </para>
    /// <para>
    /// <b>This also absorbs a later change to which columns are hidden.</b> Because
    /// the set is computed from <see cref="GanttTableColumn.IsHidden"/> at type
    /// initialisation, reclassifying a column moves it in or out of the measured set
    /// with no edit to this file. Schema order is preserved, because
    /// <see cref="PanelCellGrid"/> treats column order as significant.
    /// </para>
    /// </remarks>
    private static IReadOnlyList<string> MeasuredColumnsCore =>
        [.. GanttTableSchema.Default.Columns.Where(column => !column.IsHidden).Select(column => column.Name)];

    /// <summary>
    /// The columns the live panel measures for one configuration: the schema's visible
    /// columns MINUS the ones the user has hidden from the ribbon.
    /// </summary>
    /// <param name="settings">The workbook's configuration settings.</param>
    /// <returns>The columns to measure, in schema order.</returns>
    /// <remarks>
    /// <para>
    /// <b>Why the schema's set alone is not enough (reported from the host 2026-11-14).</b>
    /// <see cref="MeasuredColumnsCore"/> excludes the ENGINE columns, whose visibility the
    /// schema owns. A column the user hides from the <c>Columns</c> dropdown is still in that
    /// set, and Excel reports a hidden column's <c>Range.Width</c> as <c>0</c>, which
    /// <see cref="PanelCellGrid"/> correctly refuses as a non-positive width — so hiding any
    /// column turned every Refresh into "The worksheet columns could not be measured."
    /// </para>
    /// <para>
    /// The panel is a measurement of what the sheet SHOWS, so the user's choice is part of
    /// its input: excluding a hidden column also moves the plot left by that column's width,
    /// which is what makes the chart close up beside the table instead of leaving a gap
    /// where the hidden column used to be.
    /// </para>
    /// <para>
    /// A stored list that does not parse falls back to the schema's set rather than refusing:
    /// <see cref="GanttColumnVisibility.Parse"/> refuses a malformed value so a hidden column
    /// is never silently un-hidden, but that refusal belongs to the dropdown that wrote it,
    /// not to a render that only needs a width.
    /// </para>
    /// </remarks>
    public static IReadOnlyList<string> MeasuredColumnsFor(IReadOnlyDictionary<string, string> settings)
    {
        ArgumentNullException.ThrowIfNull(settings);

        ColumnVisibilityOutcome stored = GanttColumnVisibility.Parse(
            settings.TryGetValue(GanttColumnVisibility.SettingKey, out string? raw) ? raw : null);

        // Hidden is null precisely when the parse refused, so this one fallback covers both
        // the absent key and a malformed one: nothing hidden, measure the schema's set.
        IReadOnlySet<string> hidden = stored.Hidden ?? new HashSet<string>(StringComparer.Ordinal);

        // ADR-0065 D6: ONE visible-column authority. The live measurement and the future
        // export composition both read this helper, so a hidden column cannot be measured
        // by one half of the product and exported by the other. An empty result is the
        // chart-only state, not a refusal.
        return GanttColumnVisibility.VisibleColumns(hidden);
    }

    /// <summary>The setting key naming the size preset.</summary>
    private const string _sizePresetKey = "SizePreset";

    /// <summary>The setting key naming the custom width in centimetres (R8.9).</summary>
    private const string _sizeWidthCmKey = "SizeWidthCm";

    /// <summary>
    /// The approved event-date display format setting key (ADR-0016).
    /// </summary>
    private const string _dateFormatKey = "DateDisplayFormat";

    /// <summary>The setting key naming the plot range padding, in days.</summary>
    private const string _rangePaddingKey = "RangePaddingDays";

    /// <summary>The setting key naming the plot margin preset (R5.2).</summary>
    private const string _marginKey = "Margin";

    /// <summary>The setting key naming the custom plot margin, in centimetres (R5.2).</summary>
    private const string _marginCmKey = "MarginCm";

    /// <summary>The setting key naming the plot-start mode (R5.1).</summary>
    private const string _plotStartModeKey = "PlotStartMode";

    /// <summary>The setting key naming the plot-finish mode (R5.1).</summary>
    private const string _plotFinishModeKey = "PlotFinishMode";

    /// <summary>The setting key naming the explicit plot-start date (R5.1).</summary>
    private const string _plotStartDateKey = "PlotStartDate";

    /// <summary>The setting key naming the explicit plot-finish date (R5.1).</summary>
    private const string _plotFinishDateKey = "PlotFinishDate";

    /// <summary>
    /// The default plot-range padding, in days, on each side.
    /// </summary>
    /// <remarks>
    /// It was <c>7</c>. The plot extent is now snapped to whole months (owner ruling,
    /// 2026-10-02), and a 7-day pad is wider than the gap the snap is meant to
    /// resolve: it would push a 10 Jan start back to 27 Dec, contradicting the stated
    /// requirement that a 10 Jan earliest date renders from 1 Jan. Three days is the
    /// owner's figure and is what makes 10 Jan land on 1 Jan while 3 Jan escapes to
    /// 1 Dec.
    /// </remarks>
    private const int _defaultRangePaddingDays = 3;

    // The metric tokens this factory resolves. They are named here once and
    // resolved through GanttCatalogues.MetricDefault rather than being written as
    // numeric literals, because a literal here is a second authority: the previous
    // version of this file carried eight of them and six disagreed with the
    // catalogue, so the rendered chart did not match the tokens the workbook
    // publishes. A token name that is not in the catalogue now throws at
    // construction rather than silently falling back (R4.8A D5).
    private const string _outerPaddingToken = "ChartOuterPaddingPt";
    private const string _titleBandToken = "TitleBandHeightPt";
    private const string _yearBandToken = "YearBandHeightPt";
    private const string _periodBandToken = "PeriodBandHeightPt";
    private const string _minHeaderLabelWidthToken = "MinimumHeaderLabelWidthPt";
    private const string _periodLabelReferenceWidthToken = "PeriodLabelReferencePlotWidthPt";
    private const string _majorBoundaryToken = "MajorBoundaryPt";
    private const string _delineatorLineToken = "DelineatorLinePt";
    private const string _stackGapToken = "StackGapPt";
    private const string _lanePaddingTopToken = "LanePaddingTopPt";
    private const string _lanePaddingBottomToken = "LanePaddingBottomPt";
    private const string _splitterHeightToken = "SplitterHeightPt";
    private const string _spacerHeightToken = "SpacerHeightPt";
    private const string _milestoneSizeToken = "MilestoneSizePt";
    private const string _labelGapToken = "LabelGapPt";
    private const string _rowHeightToken = "GanttRowHeightPt";

    /// <inheritdoc />
    /// <remarks>
    /// The live composition: lanes anchored to their measured worksheet rows
    /// (ADR-0034), the live profile, and the calendar-year fallback for an empty table
    /// (ADR-0050). Both pins live here, in code.
    /// </remarks>
    public SceneBuildRequestOutcome Create(
        IReadOnlyList<GanttEvent> events,
        IReadOnlyDictionary<string, string> settings,
        GanttStyleRegistry registry,
        PanelCellGrid grid,
        IReadOnlyDictionary<string, double> themedMetrics) =>
        CreateCore(
            events,
            settings,
            registry,
            grid,
            themedMetrics,
            anchorLanesToRows: true,
            SceneCompositionProfile.LiveExcel,
            allowEmptyEvents: true);

    /// <summary>
    /// Builds the editable-export composition request (R6.3): the same measured inputs as
    /// <see cref="Create"/>, with the live-only members pinned off.
    /// </summary>
    /// <param name="events">The validated events to compose.</param>
    /// <param name="settings">The workbook's effective settings map.</param>
    /// <param name="registry">The workbook's style registry.</param>
    /// <param name="grid">The measured panel grid.</param>
    /// <param name="themedMetrics">The workbook's themed metric values.</param>
    /// <returns>The export request, or a typed refusal.</returns>
    /// <remarks>
    /// <para>
    /// <b>Why this cannot reuse the live request.</b> <c>SceneBuilder</c> gates lane
    /// anchoring on the request member, not on the profile, so re-profiling a live
    /// request to <see cref="SceneCompositionProfile.EditableExport"/> would silently
    /// anchor the export's lanes to worksheet rows - geometry that depends on the sheet
    /// the export was taken from. The export pins anchoring off here, in code, exactly as
    /// the live path pins it on. <see cref="ExportBoundsResolver"/> also refuses an
    /// anchored request as a second line of defence.
    /// </para>
    /// <para>
    /// <b>No empty-table fallback.</b> The live profile draws a calendar-year chart for an
    /// empty table (ADR-0050); the export contract refuses one (R6.1), so
    /// <see cref="SceneBuildRequest.AllowEmptyEvents"/> is pinned false and the scene
    /// builder's <see cref="SceneBuilderRefusal.EmptyEvents"/> surfaces for a chart-only
    /// empty composition.
    /// </para>
    /// <para>
    /// <see cref="SceneBuildRequest.Panel"/> stays null: the panel styles are supplied by
    /// <see cref="ExportBoundsResolver"/> for the selection that contributes one.
    /// </para>
    /// </remarks>
    public SceneBuildRequestOutcome CreateExport(
        IReadOnlyList<GanttEvent> events,
        IReadOnlyDictionary<string, string> settings,
        GanttStyleRegistry registry,
        PanelCellGrid grid,
        IReadOnlyDictionary<string, double> themedMetrics) =>
        CreateCore(
            events,
            settings,
            registry,
            grid,
            themedMetrics,

            // Owner ruling 2026-11-19: the export draws the data panel, so its lanes are
            // anchored to the same grid the panel is laid out from. Stacking them drifted
            // every lane off its panel row as soon as one row owned no lane.
            anchorLanesToRows: true,
            SceneCompositionProfile.EditableExport,
            allowEmptyEvents: false);

    /// <summary>
    /// The shared request assembly both public modes delegate to.
    /// </summary>
    private SceneBuildRequestOutcome CreateCore(
        IReadOnlyList<GanttEvent> events,
        IReadOnlyDictionary<string, string> settings,
        GanttStyleRegistry registry,
        PanelCellGrid grid,
        IReadOnlyDictionary<string, double> themedMetrics,
        bool anchorLanesToRows,
        SceneCompositionProfile profile,
        bool allowEmptyEvents)
    {
        ArgumentNullException.ThrowIfNull(events);
        ArgumentNullException.ThrowIfNull(settings);
        ArgumentNullException.ThrowIfNull(registry);
        ArgumentNullException.ThrowIfNull(grid);
        ArgumentNullException.ThrowIfNull(themedMetrics);

        // The range is derived from the events themselves, not from a stored date
        // range, so a refreshed chart always covers what it actually draws. A stored
        // range would be a second source of truth that survives the data changing.
        if (!TryResolveDateRange(events, settings, out DateOnly plotStart, out DateOnly plotFinish, out SceneBuildRequestRefusal? rangeRefusal, out string? rangeMessage))
        {
            return SceneBuildRequestOutcome.Refused(rangeRefusal!.Value, rangeMessage!);
        }

        if (!TryResolvePreset(settings, out SizePreset? preset, out SceneBuildRequestRefusal? presetRefusal, out string? presetMessage))
        {
            return SceneBuildRequestOutcome.Refused(presetRefusal!.Value, presetMessage!);
        }

        if (!TryParseScale(settings, out GanttTimeScale scale, out GanttPeriodLabelFormat periodFormat)
            || !TryParseDateFormat(settings, out GanttDateDisplayFormat dateFormat))
        {
            return SceneBuildRequestOutcome.Refused(
                SceneBuildRequestRefusal.InvalidSetting,
                "A configured chart setting could not be parsed into its typed form.");
        }

        PanelCellGrid measuredGrid = grid;

        // The grid's own RIGHT EDGE, not a re-sum of its columns and not the summed
        // width. The table starts at a measured origin (column B since R5.18k), so the
        // right edge is `origin + widths`: passing the widths alone placed the plot one
        // origin to the left of the table's right edge, i.e. inside the table's LAST
        // column (live report 2026-11-14, "the chart plots well into column F"). The
        // grid publishes both this edge and the panel's left edge, and the frame is
        // drawn on the same pair, so the plot and the frame cannot disagree.
        double panelRightPt = measuredGrid.PanelRightPt;
        double chrome = themedMetrics.GetValueOrDefault(
            _outerPaddingToken, GanttCatalogues.MetricDefault(_outerPaddingToken));

        // ADR-0031 D1/D2: the chart's frame margin is per side. Top and bottom are
        // the measured padding rows, so the chart's outer edge lands on a row
        // boundary the user can see; the left is ZERO so the plot sits flush against
        // the data table instead of one margin-width away from it.
        //
        // The left margin is not a tuning value. It is the gap between the table's
        // right edge and the plot's left edge, and a user reading the sheet sees a
        // visible channel of nothing between two things that are one object. The
        // right margin is untouched: the plot's right edge abuts the sheet edge and
        // the frame's right padding is what stops the last period label touching it.
        //
        // The BOTTOM margin is the TOTAL of the two reserved rows below the body
        // (ADR-0038 D1/D4): the anchor row plus the padding row. The strip below the
        // body is now two rows, and ADR-0031 D2's contract is that the chart frame
        // closes at the bottom of that whole strip. Reading the padding row alone
        // would close the frame 0.25pt too high, inside the anchor row.
        ChartPaddingPt padding = new ChartPaddingPt(
            LeftPt: 0,
            TopPt: measuredGrid.TopPaddingHeightPt,
            RightPt: chrome,
            BottomPt: measuredGrid.TotalBottomMarginHeightPt);

        // The header band heights are NOT read here any more. They used to be summed into
        // the plot's top offset; that sum was the page-coordinate origin ADR-0030
        // removes. The bands are now positioned by the scene from the reserved and
        // header rows the worksheet already carries (slice 1), so the factory has no
        // band arithmetic left to get wrong.

        // ADR-0030 D1/D2: the plot's vertical extent comes from the WORKSHEET, not from
        // the paper. `topPt` is the first body row's measured top, so lane 0 begins
        // exactly where that row does; `heightPt` is the measured total body height,
        // so the chart ends with the last row. Both were previously the preset's page
        // coordinates - a fixed 58pt offset and the remaining page height - which is
        // why a live bar sat ~2.4 rows below its own row and a 7-row chart ran ~400pt
        // past the table.
        //
        // The page no longer bounds the vertical extent (D7): a live sheet is as tall
        // as the user made it, and page-bounding it would refuse to render a 40-row
        // schedule because A4 landscape is 29 rows tall. The WIDTH budget is
        // untouched, so the plot still refuses a panel too wide to leave a readable
        // plot (R4.7H D4).
        double topPt = measuredGrid.OriginTopPt;
        double heightPt = measuredGrid.TotalRowHeightPt;

        // ADR-0050: an empty table has no measured body, so the plot takes ONE managed
        // row's height from the themed token — the same figure the row-height normaliser
        // writes to a body row, and the same one the lane metrics now use. Without it the
        // plot height was zero, PlotGeometryResolver refused, and the empty chart could
        // not be composed at all.
        if (heightPt <= 0)
        {
            heightPt = themedMetrics.GetValueOrDefault(
                _rowHeightToken, GanttCatalogues.MetricDefault(_rowHeightToken));
        }

        // R6.3: an export composition is assembled on EXPORT coordinates, not on the
        // live sheet's measured ones. The export panel starts at the origin, its padding
        // is the uniform outer margin, and the plot's top must leave room for the title,
        // year and period bands drawn ABOVE it - with the live measured top those bands
        // land at a negative Y, which Excel clamps to zero (measured on the reference
        // host, 2026-11-18: chart top -28pt, every band and frame line clamped to 0).
        // The measured column widths and row heights ARE reused: the export reproduces
        // the sheet it was taken from.
        if (profile == SceneCompositionProfile.EditableExport)
        {
            double yearBandHeightPt = themedMetrics.GetValueOrDefault(
                _yearBandToken, GanttCatalogues.MetricDefault(_yearBandToken));
            double periodBandHeightPt = themedMetrics.GetValueOrDefault(
                _periodBandToken, GanttCatalogues.MetricDefault(_periodBandToken));

            // Only the year and period bands sit above the plot. The drawn title shares the
            // year band's row over the data panel (owner ruling 2026-11-19), so it reserves
            // no height of its own; reserving one left a blank strip above the chart.
            double reservedBandsPt = yearBandHeightPt + periodBandHeightPt;

            // ONE ROW SET for the panel and the plot (owner report 2026-11-19): both span
            // exactly the rows the panel reproduces, so their bottom edges coincide. The
            // plot used to follow events.Max(RowNumber) while the panel followed every
            // measured row, which left the chart a few points past the copied table.
            int reproducedRows = events.Count == 0 ? 0 : events.Max(atEvent => atEvent.RowNumber);
            int reproducedRowCount = Math.Min(reproducedRows, measuredGrid.RowHeightsPt.Count);
            double[] reproducedHeights = [.. measuredGrid.RowHeightsPt.Take(reproducedRowCount)];

            // The export has no worksheet rows of its own, so the ANCHOR ROW the live chart
            // overhangs into is not carried across (owner ruling 2026-11-19, superseding
            // ADR-0068 D4). Carrying it made the plot-spanning bands and the closing line
            // end a few points below the copied panel's last row. Origin and worksheet
            // padding stay zero because there is no sheet.
            PanelCellGridCreationOutcome exportGridOutcome = PanelCellGrid.TryCreate(
                measuredGrid.Columns,
                reproducedHeights,
                measuredGrid.HeaderHeightPt,
                measuredGrid.RequiredColumns,
                anchorRowHeightPt: 0d,

                // An empty body is legal: the export's empty-table refusal belongs to
                // ExportBoundsResolver, not the grid.
                allowEmptyRows: true);
            if (exportGridOutcome.Grid is not { } exportGrid)
            {
                return SceneBuildRequestOutcome.Refused(
                    SceneBuildRequestRefusal.MeasurementRefused,
                    "The export panel grid could not be rebuilt from the measured one.");
            }

            measuredGrid = exportGrid;
            panelRightPt = measuredGrid.PanelRightPt;

            // A uniform outer padding on all four sides: with no anchor row there is no
            // overhang to close below, so the bottom margin equals the top and the frame
            // keeps the same 4pt breathing room the other sides have.
            padding = new ChartPaddingPt(
                LeftPt: chrome,
                TopPt: chrome,
                RightPt: chrome,
                BottomPt: chrome);

            topPt = chrome + reservedBandsPt;

            // The plot's height is the SAME summed row heights the panel is built from, so
            // plot bottom == panel bottom by construction rather than by a second sum.
            heightPt = measuredGrid.TotalRowHeightPt > 0
                ? measuredGrid.TotalRowHeightPt
                : themedMetrics.GetValueOrDefault(
                    _rowHeightToken, GanttCatalogues.MetricDefault(_rowHeightToken));
        }

        // R5.2: the plot margin, resolved once from the Margin/MarginCm settings and
        // subtracted TWICE from the width budget (owner ruling) so a visible, usable
        // plotting area is determined. The plot stays flush-left (ADR-0031 D2), so both
        // margins ride on the RIGHT chrome: the plot's right edge lands 2*margin inside
        // the page, leaving the margin as breathing room on that side without opening a
        // gap between the table and the plot. The margin never touches the measured text
        // panel, so it cannot resize a user column (R4.7H D3).
        // R8.9 / ADR-0072: while Custom is active the page presets and the margin
        // maths are ignored; the typed width is the whole width budget.
        double marginPt = SizePresets.IsCustom(preset)
            ? 0
            : GanttPlotMargins.MarginPt(ReadMargin(settings), ReadMarginCm(settings));
        double widthChromePt = marginPt * 2;

        // The single production call to the plot authority. PlotGeometryResolver owns
        // the subtraction and the bounds; this type supplies the measurements and
        // consumes the result.
        PlotGeometryOutcome geometry = PlotGeometryResolver.TryResolve(
            preset,
            panelRightPt,

            // ADR-0031 D2 put the plot flush against the table's right edge, and a 1pt
            // inset was rejected then as visibly off the edge. That ruling assumed the
            // table's right edge is where the engine columns end, but they are HIDDEN and
            // a hidden column has zero width, so the anchor column's left edge and the
            // table's visible right edge are one coordinate. Excel then anchors every
            // chart shape in the FIRST of those zero-width columns, which is why the plot
            // read as starting in column G and its left border vanished inside the table's
            // own 1pt border (owner report 2026-11-15).
            //
            // The plot therefore starts a measured inset INSIDE the anchor column
            // (GanttSheetLayout.LivePlotOriginInsetPt: 2pt, above the 1pt host threshold
            // measured by scripts/probe-plot-origin.ps1). It is passed as LEFT CHROME
            // because that is what it is — width budget the plot gives up so its origin is
            // anchored in a visible column and its edge is drawable. The RIGHT chrome is
            // unchanged: the R5.2 margin (twice) plus the frame's own outer padding.
            leftChromePt: profile == SceneCompositionProfile.LiveExcel
                ? GanttSheetLayout.LivePlotOriginInsetPt
                : 0,
            rightChromePt: widthChromePt + chrome,
            topPt: topPt,
            heightPt: heightPt,
            boundVerticallyToPage: false);

        // Lane metrics are resolved from the MEASURED grid rather than from a
        // constant, because a lane's height is the row height the user can see
        // (ADR-0026 D2). Hardcoding one would build a chart that silently disagrees
        // with the worksheet beside it — the exact defect row-height normalisation
        // exists to prevent.
        LaneMetricsResolution lanes = LaneMetricsResolver.Resolve(
            measuredGrid,
            lanePaddingTopPt: themedMetrics.GetValueOrDefault(
                _lanePaddingTopToken, GanttCatalogues.MetricDefault(_lanePaddingTopToken)),
            lanePaddingBottomPt: themedMetrics.GetValueOrDefault(
                _lanePaddingBottomToken, GanttCatalogues.MetricDefault(_lanePaddingBottomToken)),
            stackGapPt: themedMetrics.GetValueOrDefault(
                _stackGapToken, GanttCatalogues.MetricDefault(_stackGapToken)),
            splitterHeightPt: themedMetrics.GetValueOrDefault(
                _splitterHeightToken, GanttCatalogues.MetricDefault(_splitterHeightToken)),
            spacerHeightPt: themedMetrics.GetValueOrDefault(
                _spacerHeightToken, GanttCatalogues.MetricDefault(_spacerHeightToken)),

            // ADR-0050: a freshly initialised table has no body rows to measure, so the
            // lane height comes from the token the row-height normaliser writes to every
            // managed row. Without it the resolver refused NoRows and the empty chart
            // could never be composed.
            emptyBodyRowHeightPt: themedMetrics.GetValueOrDefault(
                _rowHeightToken, GanttCatalogues.MetricDefault(_rowHeightToken)));
        if (lanes.Metrics is not { } laneMetrics)
        {
            return SceneBuildRequestOutcome.Refused(
                SceneBuildRequestRefusal.MeasurementRefused,
                "The measured row heights could not be resolved into lane geometry.");
        }

        if (metrics is null)
        {
            return SceneBuildRequestOutcome.Refused(
                SceneBuildRequestRefusal.MeasurementRefused,
                "No text-measurement service is available, so the chart cannot be composed.");
        }

        if (geometry.Succeeded)
        {
            SceneBuildRequest request = BuildRequest(
                events,
                registry,
                preset!,
                measuredGrid,
                geometry,
                plotStart,
                plotFinish,
                scale,
                periodFormat,
                dateFormat,
                settings,
                padding,
                metrics,
                laneMetrics,
                themedMetrics,
                anchorLanesToRows,
                profile,
                allowEmptyEvents);

            return SceneBuildRequestOutcome.Ok(request);
        }

        return SceneBuildRequestOutcome.Refused(
            SceneBuildRequestRefusal.PlotGeometryRefused,
            DescribeGeometryRefusal(geometry));
    }

    /// <summary>
    /// The columns this factory measures, for the caller to pass to
    /// <see cref="IPanelGridMeasurementPort"/>.
    /// </summary>
    public static IReadOnlyList<string> MeasuredColumns => MeasuredColumnsCore;

    /// <summary>
    /// The caller's current day, as an injectable seam.
    /// </summary>
    /// <returns>The host's current date.</returns>
    /// <remarks>
    /// Core never reads a clock, so the factory supplies the day that
    /// <see cref="PlotRangeResolver"/> anchors its empty-table fallback to. It is virtual
    /// so a contract test can pin the default plot range without depending on the
    /// machine's date, which would otherwise fail once a year.
    /// </remarks>
    internal virtual DateOnly Today() => DateOnly.FromDateTime(DateTime.Today);
}
