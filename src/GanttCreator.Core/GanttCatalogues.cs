using System.Globalization;
using System.Text;

namespace GanttCreator.Core;

/// <summary>
/// The single code-owned first-release configuration catalogue: the
/// materialised tables of <c>_GanttCreatorConfig</c> and the catalogue hash.
/// Every value transcribes the entity guide (revision 3, 2026-09-21) and is
/// immutable; the Office writer projects this catalogue deterministically
/// (ADR-0007). No other component maintains a second list.
/// </summary>
/// <remarks>
/// <para>
/// Table names, anchors, and header rows are part of the workbook schema:
/// renaming any of them is a schema migration that bumps
/// <see cref="GanttSchemaVersion.CurrentSchemaVersion"/>. The catalogue hash
/// covers the definitions below (never raw worksheet text) so R2.9/R2.10
/// detect drift (ADR-0007 D6).
/// </para>
/// </remarks>
public static class GanttCatalogues
{
    /// <summary>The Excel Table name for the materialised type catalogue.</summary>
    public const string TypesTableName = "tblGanttTypes";

    /// <summary>The Excel Table name for the style presets.</summary>
    public const string StylesTableName = "tblGanttStyles";

    /// <summary>The Excel Table name for the metric tokens.</summary>
    public const string MetricsTableName = "tblGanttMetrics";

    /// <summary>The Excel Table name for the first-release settings.</summary>
    public const string SettingsTableName = "tblGanttSettings";

    /// <summary>
    /// The Excel Table name for the per-chart settings overrides (ADR-0078 D7).
    /// </summary>
    /// <remarks>
    /// Deliberately <b>not</b> part of <see cref="ComputeCatalogueHash"/>: its rows are
    /// workbook data the user authors per chart, not code-owned catalogue definitions.
    /// An absent table means the workbook has no overrides, which is the version-31
    /// shape and stays valid.
    /// </remarks>
    public const string ChartSettingsTableName = "tblGanttChartSettings";

    /// <summary>The Excel Table name for the add-in metadata (schema version, hash, workbook ID).</summary>
    public const string ConfigTableName = "tblGanttConfig";

    /// <summary>
    /// The six contract tables materialised on the configuration worksheet.
    /// The recovery locator counts how many of these a candidate sheet carries,
    /// so a table name is never compared against a literal elsewhere.
    /// </summary>
    public static IReadOnlyList<string> ContractTableNames { get; } =
    [
        TypesTableName,
        StylesTableName,
        MetricsTableName,
        SettingsTableName,
        ChartSettingsTableName,
        ConfigTableName,
    ];

    /// <summary>The anchor cell of <see cref="TypesTableName"/> (ADR-0007 D7).</summary>
    public const string TypesAnchor = "A1";

    /// <summary>The anchor cell of <see cref="StylesTableName"/> (ADR-0007 D7).</summary>
    public const string StylesAnchor = "A20";

    /// <summary>The anchor cell of <see cref="MetricsTableName"/> (ADR-0007 D7).</summary>
    public const string MetricsAnchor = "A40";

    /// <summary>The anchor cell of <see cref="SettingsTableName"/> (ADR-0007 D7).</summary>
    public const string SettingsAnchor = "A70";

    /// <summary>
    /// The anchor cell of <see cref="ConfigTableName"/> (ADR-0007 D7).
    /// A100 rather than the original A90: the catalogue writer writes each
    /// table's cell values BEFORE creating the ListObject (so a refused add
    /// leaves clearable cells), and values written directly adjacent to an
    /// existing table are claimed by Excel's table auto-expand before the
    /// add runs — the add is then refused with "A table can't overlap
    /// another table". R5.2's 19th setting closed the last buffer row
    /// (tblGanttSettings reached row 89, making A90 adjacent) and every
    /// live Initialise began failing (defect 2026-10-09). R5.6a's six
    /// chart-chrome colour settings grew it again, to 25 keys reaching row
    /// 95, so the anchor moved to A98; R5.18h's <c>HiddenColumns</c> key took
    /// it to 27 keys reaching row 97, so it moved once more to A99; R5.20's
    /// <c>AutoRefreshEnabled</c> key took it to 28 keys reaching row 98, so it
    /// moved again to A100. R8.8's two PNG-export settings took it to 30 keys
    /// reaching row 100, so it moved once more to A102. R8.9's two custom-size
    /// settings took it to 32 keys reaching row 102, so it moved to A104. R11.2
    /// then retired three keys, leaving four blank rows; R5.25's three settings
    /// return the table to 32 keys reaching row 102, so A104 keeps its required
    /// blank row at 103. The blank-row invariant test ties every anchor to the
    /// catalogue sizes, so future growth fails there first.
    /// </summary>
    public const string ConfigAnchor = "A104";

    /// <summary>The anchor cell of <see cref="ChartSettingsTableName"/>.</summary>
    /// <remarks>
    /// A112: <see cref="ConfigAnchor"/>'s header is row 104 and its four body rows reach
    /// row 108, so A109–A111 stay blank for Excel's table auto-expand and the per-chart
    /// table opens at A112. The blank-row invariant test ties every anchor to the
    /// catalogue sizes.
    /// </remarks>
    public const string ChartSettingsAnchor = "A112";

    /// <summary>The <see cref="ConfigTableName"/> row key for the schema version.</summary>
    public const string ConfigSchemaVersionKey = "SchemaVersion";

    /// <summary>The <see cref="ConfigTableName"/> row key for the catalogue hash.</summary>
    public const string ConfigCatalogueHashKey = "CatalogueHash";

    /// <summary>The <see cref="ConfigTableName"/> row key for the workbook's stable ID.</summary>
    public const string ConfigWorkbookIdKey = "WorkbookId";

    /// <summary>The <see cref="ConfigTableName"/> row key for the add-in version last used.</summary>
    public const string ConfigAddInVersionKey = "AddInVersionLastUsed";

    /// <summary>The <see cref="TypesTableName"/> header row, in contract order.</summary>
    public static readonly string[] TypesHeaders =
    [
        "TypeName",
        "DisplayName",
        "Kind",
        "DateMode",
        "DefaultStyleKey",
        "ColourCapability",
        "RequiresStyleKey",
        "AllowedLabelPositions",
    ];

    /// <summary>The <see cref="StylesTableName"/> header row, in contract order.</summary>
    public static readonly string[] StylesHeaders =
    [
        "StyleKey",
        "DisplayName",
        "FillColour",
        "StrokeColour",
        "HatchPattern",
        "HatchPitchPt",
        "HatchLinePt",
        "TextColour",
        "StandardOutlinePt",
        "ActivityHeightPt",
        "MilestoneSizePt",
        "DefaultLabelPosition",
        "AllowedLabelPositions",
        "ColourCapability",
        "StrokeDash",
        "HatchBackgroundColour",
    ];

    /// <summary>The <see cref="MetricsTableName"/> header row, in contract order.</summary>
    public static readonly string[] MetricsHeaders =
    [
        "MetricName",
        "DefaultValue",
        "Minimum",
        "Maximum",
    ];

    /// <summary>The <see cref="SettingsTableName"/> header row, in contract order.</summary>
    public static readonly string[] SettingsHeaders =
    [
        "SettingKey",
        "SettingValue",
    ];

    /// <summary>The <see cref="ChartSettingsTableName"/> header row, in contract order.</summary>
    public static readonly string[] ChartSettingsHeaders =
    [
        "ChartId",
        "SettingKey",
        "SettingValue",
    ];

    /// <summary>The <see cref="ConfigTableName"/> header row, in contract order.</summary>
    public static readonly string[] ConfigHeaders =
    [
        "ConfigKey",
        "ConfigValue",
    ];

    /// <summary>
    /// The metric tokens, in entity-guide "Shared metric tokens" order
    /// (name, default, valid range; all values in points). R4.7C renamed
    /// <c>LaneHeightPt</c> to <c>GanttRowHeightPt</c> and retired
    /// <c>CriticalLinePt</c> (ADR-0026 D1, ADR-0027 D4).
    /// </summary>
    public static IReadOnlyList<GanttMetricToken> Metrics { get; } =
    [
        // Owner ruling 2026-11-15: the chart's four margins are 4pt, not 6. The four
        // margins are one figure by design - this token is the frame's top, right and
        // left (the leading gutter) margin, and ADR-0038 D4 keeps the bottom equal to
        // the anchor row plus the padding row, which the row height below preserves.
        new("ChartOuterPaddingPt", 4, 0, 36),

        // ADR-0031 D2: the height of the worksheet rows that form the chart's top
        // and bottom margins. It defaults to the SAME 6pt the ChartOuterPaddingPt
        // chrome used, at the owner's request: the row exists to replace that
        // sub-row sliver with something the user can see, not to change how much
        // breathing room the chart has. Making it taller would be a second,
        // unrequested change to the margin's size wearing the costume of a
        // structural one.
        //
        // It is a separate token from YearBandHeightPt because it is a different
        // thing - a band is drawn content, this is empty margin - and because a
        // user who wants a taller margin should not have to resize the year header
        // to get it. The minimum is 0 so the margin can be collapsed entirely.
        //
        // ADR-0038 D4 REDUCES it from 6 to 5.75. The reserved strip below the body is
        // now TWO rows - the 0.25pt anchor row and this padding row - and 0.25 + 5.75
        // is the same 6pt of margin the single row used to reserve, so the chart's
        // bottom margin is unchanged in SIZE while the strip below the body gains the
        // row Excel needs to anchor the plot-spanning shapes into. Writing 6 here
        // instead would silently make the total 6.25pt, i.e. a second, unrequested
        // change to the margin wearing the costume of a structural one.
        // 3.75, so that the anchor row (0.25) plus this row is the 4pt outer padding
        // above (owner ruling 2026-11-15). It was 5.75 beside a 6pt outer padding.
        new("ChartPaddingRowHeightPt", 3.75, 0, 72),

        // ADR-0038 D1: the height of the reserved ANCHOR row, immediately below the
        // last body row. The bands, vertical grid lines, and delineators paint
        // THROUGH it and down to the closing line, which is what makes Excel resolve
        // their bottom cell anchor to a row BELOW the body. That is the whole point:
        // a row inserted at the shape's TopLeftCell row SLIDES it, while one inserted
        // at its BottomRightCell row STRETCHES it (measured 2026-10-03,
        // scripts/probe-anchor-row-height.ps1 Q2: insert at the anchor row gives
        // HeightDelta = 18, a full body row).
        //
        // So the bottom fix is deliberately NOT the mirror of ADR-0037's header
        // overlap, and anyone who "symmetrises the two edges" re-breaks the bottom.
        // A lifted bottom edge cannot create the row below the insertion point that
        // the append targets, which is why this is a RESERVED ROW rather than an
        // overlap the way the top was.
        //
        // Sub-row for the same reason the header overlap is: 0.25pt cannot reach far
        // enough to be seen, and the 4pt ceiling keeps it below one body row (18pt)
        // even if configured. Excel honours 0.25pt exactly (the same probe's Q1:
        // 0.25 and 0.5 are read back as written; 0.6 quantises DOWN to 0.5, so
        // there is no 0.75pt floor and no fallback is needed). Zero is legal and
        // reproduces the pre-ADR-0038 geometry exactly.
        new("ChartAnchorRowHeightPt", 0.25, 0, 4),
        new("TitleBandHeightPt", 24, 12, 72),
        new("YearBandHeightPt", 18, 10, 48),
        new("PeriodBandHeightPt", 16, 10, 48),
        new("MinimumHeaderLabelWidthPt", 18, 6, 72),

        // The plot width a PERIOD label's fit is evaluated against, so that hiding a
        // column cannot create or delete a label. A period band is only as wide as the
        // plot divided by the visible period count, and the plot's left edge is the
        // data table's right edge - so the visible column set, which has nothing to do
        // with the labels, decided whether nine month labels existed: the owner's
        // 2026-11-20 trace shows all nine created or all nine deleted on adjacent
        // column toggles. Measured against a fixed reference width, the same nine bands
        // always reach the same decision and a resize moves them instead of replacing
        // them. Raise it to want fewer labels, lower it to want more.
        new("PeriodLabelReferencePlotWidthPt", 480, 120, 1200),

        // ADR-0037: how far the plot-spanning shapes (plot background, alternate
        // period bands, vertical grid lines) extend UP into the header row.
        //
        // Excel resizes a shape when a row is inserted only if the insertion point
        // is STRICTLY BELOW the shape's TopLeftCell row. Measured 2026-10-03
        // (scripts/probe-frame-stretch.ps1): with the plot top exactly on the
        // header/body boundary, a row added at the TOP of the body moved the shape
        // down by a full row height and left its height alone, so the plot stayed
        // unpainted there; every other insertion point stretched correctly.
        //
        // Half a point is enough to resolve TopLeftCell to the HEADER row, which
        // moves every body insertion strictly below the anchor. It is deliberately
        // sub-row: the header paints at ZLayer.Frame (80) over the bands
        // (AlternateBand 10) and the background (Background 0), so the overlap is
        // invisible, and 0.5pt cannot reach far enough to be seen if a user hides
        // the header. The minimum is 0, which restores the exact prior behaviour
        // rather than merely reducing the overlap.
        new("PlotBandHeaderOverlapPt", 0.5, 0, 4),
        new("GanttRowHeightPt", 18, 10, 72),
        new("SplitterHeightPt", 18, 10, 72),
        new("SpacerHeightPt", 9, 0, 72),
        new("LanePaddingTopPt", 3, 0, 18),
        new("LanePaddingBottomPt", 3, 0, 18),
        new("ActivityHeightPt", 8, 2, 36),
        new("StackGapPt", 2, 0, 12),
        new("MilestoneSizePt", 8, 3, 36),
        new("LabelGapPt", 3, 0, 18),
        new("LabelHeightPt", 10, 6, 36),
        new("StandardOutlinePt", 0.75, 0, 6),
        // Owner ruling 2026-11-15: the chart's lines are hairlines. 1pt and 0.5pt both
        // render as one pixel at 100 %, so the earlier "one weight" pass was invisible on
        // the sheet; 0.25pt is Excel's thinnest line and is what actually reads differently.
        new("MajorBoundaryPt", 0.25, 0.25, 6),
        new("DelineatorLinePt", 0.75, 0.25, 6),
        new("HatchPitchPt", 4, 2, 18),
        new("HatchLinePt", 0.5, 0.25, 3),
    ];

    /// <summary>
    /// The colour tokens, in entity-guide "Shared colour and typography
    /// tokens" order (uppercase <c>#RRGGBB</c>; explicit alpha <c>FF</c>
    /// unless transparency is named). R4.7C added <c>CriticalFill</c>
    /// (ADR-0027 D2), which shares <c>CriticalStroke</c>'s value but differs by
    /// role, so the catalogue never carries a stroke token used as a fill.
    /// </summary>
    public static IReadOnlyList<GanttColourToken> Colours { get; } =
    [
        new("ActualFill", "#00B0F0"),
        new("ActualOutline", "#0070C0"),
        new("PlannedFill", "#92D050"),
        new("PlannedOutline", "#548235"),
        new("BaselineFill", "#00B050"),
        new("BaselineOutline", "#006100"),
        new("CriticalStroke", "#FF0000"),
        new("CriticalFill", "#FF0000"),
        new("CriticalOutline", "#C00000"),
        new("DelayFill", "#FF0000"),
        new("DelayText", "#FFFFFF"),
        new("DefaultText", "#000000"),
        new("ChartBackground", "#FFFFFF"),
        new("DataPanelFill", "#FFFFFF"),
        new("HeaderFill", "#FFFFFF"),
        new("YearHeaderFill", "#D9D9D9"),
        new("SplitterFill", "#FFE699"),
        new("AlternateBandFill", "#F2F2F2"),
        new("MinorGridStroke", "#D9D9D9"),
        new("MajorGridStroke", "#D9D9D9"),
        new("DelineatorStroke", "#404040"),
        new("WarningFill", "#FFF2CC"),
    ];

    /// <summary>The code-owned pastel warning fill used by non-blocking validation.</summary>
    public static ColourHex WarningFill { get; } = ColourHex.Parse(ResolveColour("WarningFill"));

    /// <summary>
    /// The 6 typography tokens, in entity-guide order (bold flags for
    /// <c>YearFontSizePt</c>, <c>TitleFontSizePt</c>, and
    /// <c>DelineatorFontSizePt</c>).
    /// </summary>
    /// <remarks>
    /// <c>HeaderFontSizePt</c> is the 9pt regular type the chart's period band
    /// already renders, so the live table's header row and the band above the plot
    /// read as one heading rather than two (owner ruling 2026-11-14). The same
    /// <c>isBold: false</c> flag drives the write, which is what makes the header
    /// regular even though Excel's table style bolds it by default.
    /// </remarks>
    public static IReadOnlyList<GanttTypographyToken> Typography { get; } =
    [
        new("FontFamily", "Aptos", isBold: false),
        new("BodyFontSizePt", "8", isBold: false),
        new("HeaderFontSizePt", "9", isBold: false),
        new("YearFontSizePt", "9", isBold: true),
        new("TitleFontSizePt", "11", isBold: true),
        new("DelineatorFontSizePt", "8", isBold: true),
    ];

    /// <summary>
    /// The 17 schema-v7 setting definitions approved by ADR-0007, ADR-0014, and
    /// ADR-0016, plus the two added by the R4 QA review's schema bump (owner
    /// permitted), plus the two R5.1 explicit plot dates.
    /// <c>DateDisplayFormat</c> is appended before the two new keys so
    /// the pre-existing contract order is preserved; the order is part of the schema
    /// contract, not an incidental listing detail.
    /// </summary>
    public static IReadOnlyList<GanttSettingDefinition> Settings { get; } =
    [
        new("ChartTitle", "Gantt Chart"),
        new("ShowTitle", "TRUE"),
        new("TimeScale", "Month"),
        new("PeriodLabelFormat", "MMM"),
        new("LegendPosition", "Right"),
        new("ExportIncludeDataPanel", "TRUE"),
        new("ExportIncludeLegend", "TRUE"),
        new("PlotStartMode", "DataRange"),
        new("PlotFinishMode", "DataRange"),
        new("PlotStartDate", string.Empty),
        new("PlotFinishDate", string.Empty),
        new("AlternateBanding", "TRUE"),
        new("DateDisplayFormat", nameof(GanttDateDisplayFormat.DdMMMyy)),

        // Schema version 7. These two were read by the scene-request factory from the
        // very first version of R4.8A but were never part of the approved key set, so
        // `ValidateSettings` could not return them and BOTH always fell back: the
        // output-size preset was permanently A4-portrait and the plot range padding was
        // permanently 7 days, with the code paths reading them looking entirely live.
        // A senior QA review of R4 found this; the owner's ruling permitted the schema
        // bump that adding a key requires.
        //
        // `SizePreset` values are validated against `SizePresets.ByKey` by the
        // factory, which refuses an unknown key and names the alternatives; this row
        // therefore carries the default key rather than teaching the catalogue the
        // full enum. `RangePaddingDays` is an integer the factory reads with a
        // non-negative floor, so a stored value outside that range falls back to 7
        // rather than producing a negative plot range.
        new("SizePreset", "A4Portrait"),
        new("RangePaddingDays", "7"),

        // Schema version 14 (R5.2). The plot margin is a two-key pair: `Margin`
        // names the Windows page-margin preset (or `Custom`) and `MarginCm` carries
        // the user-entered centimetre value used only when `Margin` is `Custom`. The
        // margin is subtracted twice from the layout width to determine the usable
        // plotting area; it never touches the measured text panel (R4.7H D3). The
        // reader validates `Margin` against the closed `GanttPlotMargins` set and
        // `MarginCm` as a finite centimetre value in the permitted band.
        new("Margin", nameof(GanttPlotMargin.Normal)),
        new("MarginCm", GanttPlotMargins.DefaultCustomCm.ToString("R", CultureInfo.InvariantCulture)),

        // Schema version 20 (R5.6a). The chart-chrome colours: the frame the
        // entities sit on, rather than any entity's own style. They are
        // settings rather than style rows because they belong to the chart as
        // a whole, and the workbook owns them the same way it owns the chart
        // title and the banding and grid switches above.
        //
        // Each default is the approved colour-token value, so the catalogue
        // and the token table cannot disagree; a test pins that equality.
        new(GanttChartChrome.SettingKeyFor(GanttChartChromeRole.Background), GanttChartChrome.DefaultHexFor(GanttChartChromeRole.Background)),
        new(GanttChartChrome.SettingKeyFor(GanttChartChromeRole.AlternateBand), GanttChartChrome.DefaultHexFor(GanttChartChromeRole.AlternateBand)),
        new(GanttChartChrome.SettingKeyFor(GanttChartChromeRole.MajorGrid), GanttChartChrome.DefaultHexFor(GanttChartChromeRole.MajorGrid)),
        new(GanttChartChrome.SettingKeyFor(GanttChartChromeRole.YearHeader), GanttChartChrome.DefaultHexFor(GanttChartChromeRole.YearHeader)),
        new(GanttChartChrome.SettingKeyFor(GanttChartChromeRole.PeriodHeader), GanttChartChrome.DefaultHexFor(GanttChartChromeRole.PeriodHeader)),

        // Schema version 22 (ADR-0055). `ProtectGanttSheet` records that the add-in
        // OWNS protection of the visible Gantt worksheet, and is also the user's
        // switch for the feature.
        //
        // Ownership has to be recorded, because the guard cannot otherwise tell its
        // own protection from the user's: a protected sheet refuses every write
        // (ADR-0008 D4), so protecting the sheet to lock the chart shapes would make
        // the add-in refuse to refresh the very worksheet it protects. `FALSE` means
        // the add-in neither protects nor re-protects, and the sheet behaves exactly
        // as it did before this key existed.
        //
        // The sheet is protected with `DrawingObjects:=true` (without it `Shape.Locked`
        // is inert), `Contents:=true` (locked cells, so the schema's `IsLocked` columns
        // stay read-only) and `UserInterfaceOnly:=true` (so code may still write), and
        // deliberately with NO password: this is accidental-edit prevention, not
        // security, and a password we do not store could never be re-entered.
        new("ProtectGanttSheet", "TRUE"),

        // Schema version 24 (R5.18h). `HiddenColumns` stores the comma-separated schema
        // display names of the table columns the USER has hidden from the ribbon's column
        // dropdown, so the choice survives opening the workbook in another instance.
        //
        // It is one key rather than one key per column because the set is small, ordered
        // and written by exactly one method (`GanttColumnVisibility.Format`), and because
        // a per-column group would multiply the schema by five for the same information.
        // The value is strictly parsed: an unreadable list is REFUSED, never silently read
        // as "nothing hidden", which would un-hide the user's columns and look like a
        // fresh workbook. A blank default means nothing is hidden.
        new(GanttColumnVisibility.SettingKey, string.Empty),

        // Schema version 25 (R5.20). `AutoRefreshEnabled` is the user's switch for
        // the coalesced automatic refresh, persisted with the workbook so the choice
        // survives opening the file in another instance.
        //
        // It is required rather than session state for the reason the column-visibility
        // key is required: the user switches it off to work without COM churn and would
        // not expect the next file open to switch it back on. `TRUE` is the default every
        // release has shipped, so a workbook written before the key existed behaves
        // exactly as it did (GanttAutoRefresh.Parse treats an absent or unreadable value
        // as enabled, so a typo cannot silently stop every automatic pass).
        //
        // The switch never relaxes the render contract: an explicit Refresh is still a
        // full validation and repair pass, and an enabled automatic pass still reads and
        // validates the complete table before mutating a shape (ADR-0050 D6).
        new(GanttAutoRefresh.SettingKey, GanttAutoRefresh.EnabledValue),

        // Schema version 28 (R8.8). The PNG export remembers two user choices: the split
        // button's main-action target and the folder the last successful file write went to.
        // Both are persisted with the workbook for the same reason the automatic-refresh
        // switch is - the choice survives opening the file in another instance.
        // `PngExportTarget` is validated against its closed two-value set by the reader; a
        // bad value is refused, never defaulted behind the user's back. `LastPngExportFolder`
        // accepts any text and the export falls back to the workbook's folder when it names
        // no existing directory.
        new(GanttPngExport.TargetSettingKey, GanttPngExport.ClipboardValue),
        new(GanttPngExport.FolderSettingKey, string.Empty),

        // Schema version 29 (R8.9). The custom export canvas carries its two
        // centimetre dimensions. They are appended at the end so a version-28
        // workbook's key list is an exact prefix, which is what lets the additive
        // repair (ADR-0073) prove that only settings rows were added. Defaults are
        // A4 landscape so switching to Custom starts from a familiar page.
        new("SizeWidthCm", "29.7"),
        new("SizeHeightCm", "21.0"),

        // Schema version 33 (R5.25). The `Duration` display mode and the workbook's
        // working calendar. All three are appended so a version-32 key list is an exact
        // prefix and the additive repair (ADR-0073) can upgrade the workbook in place.
        //
        // `DurationMode` is per chart through the override table, but the default chart
        // still writes this global row, exactly as it writes every other setting. The
        // calendar keys are deliberately workbook-global: one working week and one
        // holiday list are shared by every chart sheet, and the chart-settings validator
        // refuses them as overrides so two charts cannot disagree about the calendar.
        //
        // The calendar is configuration metadata, not schedule data: no activity, date,
        // or description is stored here, and the VeryHidden sheet remains the only
        // workbook-scoped home the invariant permits.
        new(GanttDurationModes.SettingKey, GanttDurationModes.DefaultText),
        new(WorkingCalendarSettings.WorkingDaysKey, WorkingCalendarSettings.DefaultWorkingDays),
        new(WorkingCalendarSettings.WorkingHolidaysKey, WorkingCalendarSettings.EmptyHolidays),
    ];

    private static readonly Dictionary<string, Func<GanttStylePreset>> _resolvers = new(StringComparer.Ordinal)
    {
        ["Splitter"] = () => Preset(
            "Splitter", "Splitter", "SplitterFill", null, GanttHatchPattern.None, "DefaultText",
            null, "SplitterHeightPt", null),
        ["Spacer"] = () => Preset(
            "Spacer", "Spacer", null, null, GanttHatchPattern.None, "DefaultText",
            null, "SpacerHeightPt", null),
        ["AsBuiltActivity"] = () => Preset(
            "AsBuiltActivity", "As-Built Activity", "ActualFill", "ActualOutline",
            GanttHatchPattern.None, "DefaultText", "StandardOutlinePt", "ActivityHeightPt", null),
        ["AsPlannedActivity"] = () => Preset(
            "AsPlannedActivity", "As-Planned Activity", "PlannedFill", "PlannedOutline",
            GanttHatchPattern.None, "DefaultText", "StandardOutlinePt", "ActivityHeightPt", null),
        ["BaselineActivity"] = () => Preset(
            "BaselineActivity", "Baseline Activity", "BaselineFill", "BaselineOutline",
            GanttHatchPattern.None, "DefaultText", "StandardOutlinePt", "ActivityHeightPt", null),
        ["CriticalInterval"] = () => Preset(
            "CriticalInterval", "Critical Interval", "CriticalFill", "CriticalStroke",
            GanttHatchPattern.None, "DefaultText", null, "ActivityHeightPt", null),
        ["DelayEvent"] = () => Preset(
            "DelayEvent", "Delay Event", "DelayFill", "CriticalOutline",
            GanttHatchPattern.None, "DelayText", "StandardOutlinePt", "ActivityHeightPt", null),
        ["AsBuiltProcurement"] = () => Preset(
            "AsBuiltProcurement", "As-Built Procurement", "ActualFill", "ActualOutline",
            GanttHatchPattern.ForwardDiagonal, "DefaultText", "StandardOutlinePt", "ActivityHeightPt", null,
            hatchBackgroundToken: "ChartBackground"),
        ["AsPlannedProcurement"] = () => Preset(
            "AsPlannedProcurement", "As-Planned Procurement", "PlannedFill", "PlannedOutline",
            GanttHatchPattern.ForwardDiagonal, "DefaultText", "StandardOutlinePt", "ActivityHeightPt", null,
            hatchBackgroundToken: "ChartBackground"),
        ["BaselineProcurement"] = () => Preset(
            "BaselineProcurement", "Baseline Procurement", "BaselineFill", "BaselineOutline",
            GanttHatchPattern.ForwardDiagonal, "DefaultText", "StandardOutlinePt", "ActivityHeightPt", null,
            hatchBackgroundToken: "ChartBackground"),
        ["AsBuiltMilestone"] = () => Preset(
            "AsBuiltMilestone", "As-Built Milestone", "ActualFill", "ActualOutline",
            GanttHatchPattern.None, "DefaultText", "StandardOutlinePt", null, "MilestoneSizePt"),
        ["AsPlannedMilestone"] = () => Preset(
            "AsPlannedMilestone", "As-Planned Milestone", "PlannedFill", "PlannedOutline",
            GanttHatchPattern.None, "DefaultText", "StandardOutlinePt", null, "MilestoneSizePt"),
        ["BaselineMilestone"] = () => Preset(
            "BaselineMilestone", "Baseline Milestone", "BaselineFill", "BaselineOutline",
            GanttHatchPattern.None, "DefaultText", "StandardOutlinePt", null, "MilestoneSizePt"),
        ["CriticalMilestone"] = () => Preset(
            "CriticalMilestone", "Critical Milestone", "CriticalStroke", "CriticalOutline",
            GanttHatchPattern.None, "DefaultText", "StandardOutlinePt", null, "MilestoneSizePt"),
        ["DefaultDelineator"] = () => Preset(
            "DefaultDelineator", "Delineator", null, "DelineatorStroke",
            GanttHatchPattern.None, "DefaultText", "DelineatorLinePt", null, null),
        // The two custom types carry a code-owned default preset so a row whose
        // named style is absent - no custom style chosen, or the one it named was
        // deleted - still resolves to a renderable style. The tokens are the
        // As-Planned ones, so the fallback looks like the As-Planned family until
        // the user assigns a custom style. An earlier revision passed null for
        // every colour and metric token, which resolved to an empty fill, an
        // empty stroke, and zero height and size: a degenerate style that drew
        // nothing and produced a shape the host could refuse mid-refresh.
        ["CustomActivity"] = () => Preset(
            "CustomActivity", "Custom Activity", "PlannedFill", "PlannedOutline",
            GanttHatchPattern.None, "DefaultText", "StandardOutlinePt", "ActivityHeightPt", null),
        ["CustomMilestone"] = () => Preset(
            "CustomMilestone", "Custom Milestone", "PlannedFill", "PlannedOutline",
            GanttHatchPattern.None, "DefaultText", "StandardOutlinePt", null, "MilestoneSizePt"),
    };

    /// <summary>
    /// The built-in style presets, in <see cref="EntityTypeCatalog.Entries"/>
    /// order: one row per entry whose <c>DefaultStyleKey</c> is non-empty
    /// (17 of 17; <c>Custom Activity</c> and <c>Custom Milestone</c> carry a
    /// code-owned default preset so the scene always resolves a style even when
    /// the user has not chosen a named style, or the one they named was deleted).
    /// Each preset resolves its colours and metrics from the token defaults
    /// above (ADR-0007 D7).
    /// </summary>
    public static IReadOnlyList<GanttStylePreset> StylePresets { get; } =
        [
            .. EntityTypeCatalog.Entries
                .Where(entry => entry.DefaultStyleKey.Length > 0)
                .Select(entry => GetPreset(entry.DefaultStyleKey)),
        ];

    /// <summary>
    /// The projected <c>tblGanttTypes</c> rows, in
    /// <see cref="EntityTypeCatalog.Entries"/> order (16 rows). Allowed
    /// label positions are ordinal-sorted for deterministic serialisation;
    /// an empty set serialises as empty (the position is resolved from the
    /// row's required named style).
    /// </summary>
    public static IReadOnlyList<GanttTypeCatalogueRow> TypeRows { get; } =
        [
            .. EntityTypeCatalog.Entries
                .Select(entry => new GanttTypeCatalogueRow(
                    TypeName: entry.Type.ToString(),
                    DisplayName: entry.DisplayName,
                    Kind: entry.Kind.ToString(),
                    DateMode: entry.DateMode.ToString(),
                    DefaultStyleKey: entry.DefaultStyleKey,
                    ColourCapability: entry.ColourCapability.ToString(),
                    RequiresStyleKey: entry.RequiresStyleKey ? "TRUE" : "FALSE",
                    AllowedLabelPositions: string.Join(
                        " ",
                        entry.AllowedLabelPositions
                            .Select(position => position.ToString())
                            .OrderBy(name => name, StringComparer.Ordinal)))),
        ];

    /// <summary>
    /// Resolves the built-in style preset for a style key from the token
    /// defaults. The mapping transcribes the entity guide's per-type default
    /// styles; an unknown key is not a preset and throws (the guard's
    /// positive test lives in <c>GanttConfigCatalogueTests</c>).
    /// </summary>
    /// <param name="styleKey">The exact style key.</param>
    /// <returns>The resolved preset.</returns>
    /// <exception cref="ArgumentNullException">Thrown when <paramref name="styleKey"/> is null.</exception>
    /// <exception cref="ArgumentOutOfRangeException">
    /// Thrown when the style key is not a built-in preset key.
    /// </exception>
    public static GanttStylePreset GetPreset(string styleKey) =>
        _resolvers.TryGetValue(styleKey, out Func<GanttStylePreset>? resolve)
            ? resolve()
            : throw new ArgumentOutOfRangeException(
                nameof(styleKey),
                styleKey,
                "Style key is not a built-in preset key.");

    /// <summary>
    /// Tries to find a built-in style preset by key without throwing.
    /// </summary>
    /// <param name="styleKey">The style key to look up.</param>
    /// <param name="preset">The matching preset, or null when not found.</param>
    /// <returns>True when a preset exists for the key.</returns>
    public static bool TryGetPreset(string styleKey, out GanttStylePreset? preset)
    {
        if (_resolvers.TryGetValue(styleKey, out Func<GanttStylePreset>? resolve)
            && resolve is not null)
        {
            preset = resolve();
            return true;
        }

        preset = null;
        return false;
    }

    /// <summary>
    /// Resolves one preset from token names; a null token name means the
    /// column is not applicable and resolves to empty/0 (documented in
    /// ADR-0007 D7).
    /// </summary>
    private static GanttStylePreset Preset(
        string styleKey,
        string displayName,
        string? fillToken,
        string? strokeToken,
        GanttHatchPattern hatchPattern,
        string textToken,
        string? outlineToken,
        string? heightToken,
        string? milestoneToken,
        GanttStrokeDash strokeDash = GanttStrokeDash.Solid,
        string? hatchBackgroundToken = null)
    {
        // Named, not a bare LINQ failure: this guard can only fire when a preset row
        // and the entity catalogue disagree, and the message has to say which style
        // key broke so the two tables can be reconciled. The invariant itself is
        // pinned by StylePresets_contains_one_row_per_non_empty_DefaultStyleKey.
        EntityTypeDefinition definition = EntityTypeCatalog.Entries.FirstOrDefault(entry =>
                string.Equals(entry.DefaultStyleKey, styleKey, StringComparison.Ordinal))
            ?? throw new InvalidOperationException(
                $"Built-in style '{styleKey}' has no matching entity-type definition.");
        GanttLabelPosition defaultLabelPosition = styleKey switch
        {
            "DelayEvent" => GanttLabelPosition.Inside,
            "CriticalInterval" or "Spacer" => GanttLabelPosition.None,
            "Splitter" => GanttLabelPosition.PlotCentre,
            _ => GanttLabelPosition.Auto,
        };
        double outline = outlineToken is null ? 0 : ResolveMetric(outlineToken);
        double height = heightToken is null ? 0 : ResolveMetric(heightToken);
        double milestone = milestoneToken is null ? 0 : ResolveMetric(milestoneToken);
        return new GanttStylePreset(
            styleKey,
            displayName,
            fillToken is null ? string.Empty : ResolveColour(fillToken),
            strokeToken is null ? string.Empty : ResolveColour(strokeToken),
            hatchPattern,
            ResolveMetric("HatchPitchPt"),
            ResolveMetric("HatchLinePt"),
            ResolveColour(textToken),
            outline,
            height,
            milestone,
            defaultLabelPosition,
            definition.AllowedLabelPositions,
            definition.ColourCapability,
            strokeDash,
            hatchBackgroundToken is null ? string.Empty : ResolveColour(hatchBackgroundToken));
    }

    /// <summary>
    /// Returns the effective default of a named metric token.
    /// </summary>
    /// <param name="tokenName">The metric token name, e.g. <c>TitleBandHeightPt</c>.</param>
    /// <returns>The token's default value.</returns>
    /// <exception cref="ArgumentException">
    /// Thrown when <paramref name="tokenName"/> is not a metric token in
    /// <see cref="Metrics"/>. Thrown rather than defaulted, because a silently
    /// invented value is a second authority that disagrees with the catalogue
    /// at some margin and presents as a layout bug (R4.8A D5).
    /// </exception>
    /// <remarks>
    /// <para>
    /// <b>This is the single authority for a metric default.</b> It exists because the
    /// scene-request factory previously carried its own numeric literals for eight
    /// tokens, and six of them disagreed with the catalogue — a title band of 14pt
    /// against a catalogue default of 24pt, for instance. Those literals could never
    /// be corrected by editing <c>tblGanttMetrics</c>, because the reader validated
    /// that table and then discarded it.
    /// </para>
    /// <para>
    /// Note that the value is the token's <em>default</em>, not a user override:
    /// <c>ExcelConfigCatalogueReader.ValidateMetrics</c> requires each stored default
    /// to equal the code-owned default exactly, so a user cannot currently edit a
    /// metric. Resolving from the catalogue is therefore not an approximation of the
    /// stored value — it is provably the same value the workbook would return.
    /// </para>
    /// </remarks>
    public static double MetricDefault(string tokenName)
    {
        ArgumentNullException.ThrowIfNull(tokenName);
        foreach (GanttMetricToken token in Metrics)
        {
            if (string.Equals(token.Name, tokenName, StringComparison.Ordinal))
            {
                return token.DefaultValue;
            }
        }

        throw new ArgumentException(
            $"'{tokenName}' is not a metric token in the Gantt Creator catalogue.",
            nameof(tokenName));
    }

    /// <summary>The code-owned name of the label body font-size token.</summary>
    public const string LabelBodyFontSizeTokenName = "BodyFontSizePt";

    /// <summary>The code-owned name of the label font-family token.</summary>
    public const string LabelFontFamilyTokenName = "FontFamily";

    /// <summary>
    /// The label typography's body font size, in points.
    /// </summary>
    /// <remarks>
    /// <b>This is the single authority for the size a label is MEASURED at.</b> It
    /// existed as a catalogue token nobody read: <c>AptosTextMetrics</c> hardcoded
    /// 8pt in its parameterless constructor while the scene emitted no
    /// <c>fontSizePt</c> at all, so the host rendered its own default and the box the
    /// scene sized from the 8pt measurement could not contain the text the host drew.
    /// Both the measuring seam and the emitting style now read this one value.
    /// </remarks>
    public static double LabelBodyFontSizePt =>
        TypographyDefault(LabelBodyFontSizeTokenName);

    /// <summary>The label typography's font family name.</summary>
    /// <remarks>
    /// Read for the same reason as <see cref="LabelBodyFontSizePt"/>. The advances
    /// in the measurement table are Aptos advances, so a host rendering any other
    /// family measures against the wrong font.
    /// </remarks>
    public static string LabelFontFamily =>
        TypographyDefaultText(LabelFontFamilyTokenName);

    /// <summary>
    /// The catalogue value of a typography token, as text.
    /// </summary>
    /// <param name="tokenName">The token name, matched Ordinal.</param>
    /// <returns>The token's value verbatim.</returns>
    /// <exception cref="ArgumentException">
    /// The name is not a typography token. Thrown rather than defaulted, for the same
    /// reason <see cref="MetricDefault"/> throws: a defaulted value is a second
    /// authority that disagrees with the catalogue (R4.8A D5).
    /// </exception>
    public static string TypographyDefaultText(string tokenName)
    {
        ArgumentNullException.ThrowIfNull(tokenName);
        foreach (GanttTypographyToken token in Typography)
        {
            if (string.Equals(token.Name, tokenName, StringComparison.Ordinal))
            {
                return token.Value;
            }
        }

        throw new ArgumentException(
            $"'{tokenName}' is not a typography token in the Gantt Creator catalogue.",
            nameof(tokenName));
    }

    /// <summary>
    /// The catalogue value of a typography token, parsed as points.
    /// </summary>
    /// <param name="tokenName">The token name, matched Ordinal.</param>
    /// <returns>The token's value as a positive point size.</returns>
    /// <exception cref="ArgumentException">
    /// The name is not a typography token, or its value is not a finite positive
    /// number. A malformed size would become a zero-width or absurd box, so it is
    /// refused at the catalogue rather than at the shape.
    /// </exception>
    public static double TypographyDefault(string tokenName)
    {
        string value = TypographyDefaultText(tokenName);
        bool parsedOk =
            double.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture, out double parsed)
            && double.IsFinite(parsed)
            && parsed > 0;

        return parsedOk
            ? parsed
            : throw new ArgumentException(
                $"Typography token '{tokenName}' has a value that is not a positive point size: '{value}'.",
                nameof(tokenName));
    }

    /// <summary>
    /// The bold flag of a typography token.
    /// </summary>
    /// <param name="tokenName">The token name, matched Ordinal.</param>
    /// <returns>The token's bold flag.</returns>
    /// <exception cref="ArgumentException">
    /// The name is not a typography token, for the same reason
    /// <see cref="TypographyDefaultText"/> throws rather than defaulting.
    /// </exception>
    /// <remarks>
    /// The flag belongs to the token, not to a call site: a header that is regular in
    /// the entity guide and bold on the sheet is one decision with two spellings.
    /// </remarks>
    public static bool TypographyDefaultIsBold(string tokenName)
    {
        ArgumentNullException.ThrowIfNull(tokenName);
        foreach (GanttTypographyToken token in Typography)
        {
            if (string.Equals(token.Name, tokenName, StringComparison.Ordinal))
            {
                return token.IsBold;
            }
        }

        throw new ArgumentException(
            $"'{tokenName}' is not a typography token in the Gantt Creator catalogue.",
            nameof(tokenName));
    }

    /// <summary>
    /// Returns the code-owned default for a settings key, or <see langword="null"/>
    /// when the key is not in the approved set.
    /// </summary>
    /// <param name="key">The settings key, for example <c>ChartTitle</c>.</param>
    /// <returns>The key's default value, or <see langword="null"/> when unknown.</returns>
    /// <remarks>
    /// <b>Why this exists (ADR-0030 D6).</b> Initialise writes the table title cell
    /// from the stored <c>ChartTitle</c> setting. Restating the title as a literal at
    /// the write site would make it a second authority that could disagree with the
    /// settings table and with the export composition's title entity — the same defect
    /// class as the three plot-anchor copies slice 1 just removed.
    /// <para>
    /// It returns <see langword="null"/> rather than throwing, because
    /// the Office initialiser needs a <em>fallback</em>: a workbook whose
    /// settings table has not been read yet still gets a sensible title. A caller
    /// that requires the key to exist should say so at its own call site rather than
    /// have this accessor decide by throwing.
    /// </para>
    /// </remarks>
    public static string? SettingDefault(string key)
    {
        ArgumentNullException.ThrowIfNull(key);
        foreach (GanttSettingDefinition setting in Settings)
        {
            if (string.Equals(setting.Key, key, StringComparison.Ordinal))
            {
                return setting.DefaultValue;
            }
        }

        return null;
    }

    /// <summary>
    /// Reports whether a name is a metric token, without throwing.
    /// </summary>
    /// <param name="tokenName">The candidate token name.</param>
    /// <returns><see langword="true"/> when the name is a metric token.</returns>
    public static bool IsMetricToken(string? tokenName)
    {
        if (tokenName is null)
        {
            return false;
        }

        foreach (GanttMetricToken token in Metrics)
        {
            if (string.Equals(token.Name, tokenName, StringComparison.Ordinal))
            {
                return true;
            }
        }

        return false;
    }

    private static string ResolveColour(string tokenName) =>
        Colours.First(token => token.Name == tokenName).HexValue;

    private static double ResolveMetric(string tokenName) => MetricDefault(tokenName);

    /// <summary>
    /// Computes the catalogue hash (ADR-0007 D6): SHA-256 over the canonical,
    /// culture-invariant serialisation of the code-owned catalogue
    /// definitions, as lowercase hex. Never computed over worksheet text.
    /// </summary>
    /// <returns>The 64-character lowercase hexadecimal digest.</returns>
    public static string ComputeCatalogueHash()
    {
        StringBuilder builder = new StringBuilder();
        AppendLine(builder, $"schema|{GanttSchemaVersion.CurrentSchemaVersion.ToString(CultureInfo.InvariantCulture)}");
        AppendTableHeader(builder, TypesTableName, TypesHeaders);
        foreach (GanttTypeCatalogueRow row in TypeRows)
        {
            AppendLine(
                builder,
                Join(row.TypeName, row.DisplayName, row.Kind, row.DateMode, row.DefaultStyleKey,
                    row.ColourCapability, row.RequiresStyleKey, row.AllowedLabelPositions));
        }

        AppendTableHeader(builder, StylesTableName, StylesHeaders);
        foreach (GanttStylePreset preset in StylePresets)
        {
            AppendLine(
                builder,
                Join(
                    preset.StyleKey, preset.DisplayName, preset.FillColour, preset.StrokeColour,
                    preset.HatchPattern.ToString(),
                    Format(preset.HatchPitchPt), Format(preset.HatchLinePt), preset.TextColour,
                    Format(preset.StandardOutlinePt), Format(preset.ActivityHeightPt),
                    Format(preset.MilestoneSizePt),
                    preset.DefaultLabelPosition.ToString(),
                    string.Join(
                        " ",
                        preset.AllowedLabelPositions
                            .Select(position => position.ToString())
                            .OrderBy(name => name, StringComparer.Ordinal)),
                    preset.ColourCapability.ToString(),
                    preset.StrokeDash.ToString(),
                    preset.HatchBackgroundColour));
        }

        AppendTableHeader(builder, MetricsTableName, MetricsHeaders);
        foreach (GanttMetricToken metric in Metrics)
        {
            AppendLine(
                builder,
                Join(metric.Name, Format(metric.DefaultValue), Format(metric.Minimum), Format(metric.Maximum)));
        }

        AppendLine(builder, "colours|Name,Hex");
        foreach (GanttColourToken colour in Colours)
        {
            AppendLine(builder, Join(colour.Name, colour.HexValue));
        }

        AppendLine(builder, "typography|Name,Value,IsBold");
        foreach (GanttTypographyToken typography in Typography)
        {
            AppendLine(builder, Join(typography.Name, typography.Value, typography.IsBold ? "TRUE" : "FALSE"));
        }

        AppendTableHeader(builder, SettingsTableName, SettingsHeaders);
        foreach (GanttSettingDefinition setting in Settings)
        {
            AppendLine(builder, Join(setting.Key, setting.DefaultValue));
        }

        byte[] digest = System.Security.Cryptography.SHA256.HashData(
            Encoding.UTF8.GetBytes(builder.ToString()));
        return Convert.ToHexStringLower(digest);
    }

    private static void AppendTableHeader(StringBuilder builder, string tableName, string[] headers) =>
        AppendLine(builder, $"{tableName}|{string.Join(",", headers)}");

    private static void AppendLine(StringBuilder builder, string line)
    {
        _ = builder.Append(line);
        _ = builder.Append('\n');
    }

    private static string Join(params string[] values) => string.Join("|", values);

    private static string Format(double value) => value.ToString("R", CultureInfo.InvariantCulture);
}
