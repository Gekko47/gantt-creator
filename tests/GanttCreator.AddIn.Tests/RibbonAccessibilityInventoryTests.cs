using System.Xml.Linq;
using static GanttCreator.AddIn.Tests.RibbonTestSupport;

namespace GanttCreator.AddIn.Tests;

/// <summary>
/// The R9.5 accessibility inventory of the shipped RibbonX document: keytips, screentips,
/// supertips, label sources, the pinned control set, and the offline-only help rule.
/// </summary>
/// <remarks>
/// <para>
/// Every fact parses <see cref="GanttRibbon.GetCustomUI"/> — the string Excel receives — through
/// <see cref="XDocument"/>, never a hand-copied list. The pinned inventory below is the one
/// deliberate literal: it is the expected document, and the test fails when the document and the
/// pin disagree in either direction. Adding a control to the XML without adding it here is the
/// defect the pin exists to catch, and the positive control proves the comparison names it.
/// </para>
/// <para>
/// The control set is every id-bearing RibbonX control element. <c>item</c> rows inside a
/// <c>dropDown</c> are option tokens, not controls, and are excluded; <c>splitButton</c> is a
/// container whose primary <c>button</c> is the actionable control. The element-to-kind mapping
/// is in <see cref="KindOf"/>.
/// </para>
/// <para>
/// The inventory records the label source rather than the label text: <see
/// cref="RibbonLabelSource.Literal"/>, <see cref="RibbonLabelSource.Getter"/>, <see
/// cref="RibbonLabelSource.AdjacentLabelControl"/> for a drop-down or edit box named by the
/// <c>labelControl</c> beside it, <see cref="RibbonLabelSource.PrimaryScreentip"/> for a split
/// menu named by its primary's screentip, and <see cref="RibbonLabelSource.None"/> for structural
/// elements. Every entry's backing is <see cref="AccessibilityStringBacking.RibbonXml"/>: the
/// RibbonX document is the resource, and no individual label is a resx key.
/// </para>
/// </remarks>
[Collection("diagnostics-service")]
public sealed class RibbonAccessibilityInventoryTests
{
    /// <summary>The user-facing text attributes the offline-link rule scans.</summary>
    private static readonly string[] UserFacingTextAttributes =
    [
        "label",
        "screentip",
        "supertip",
        "title",
    ];

    /// <summary>
    /// The current document control set, in document order. Derived from
    /// <c>src/GanttCreator.AddIn/RibbonResources/Ribbon.xml</c> on 2026-12-10; the derivation
    /// (not this list) is the authority, and the equality fact fails in both directions.
    /// </summary>
    private static readonly RibbonInventoryEntry[] PinnedInventory =
    [
        new("tabGanttCreator", RibbonControlKind.Tab, RibbonLabelSource.Literal, null, false, false, AccessibilityStringBacking.RibbonXml),
        new("grpGetStarted", RibbonControlKind.Group, RibbonLabelSource.Literal, null, false, false, AccessibilityStringBacking.RibbonXml),
        new("btnInitialiseSheet", RibbonControlKind.Button, RibbonLabelSource.Literal, "I", true, true, AccessibilityStringBacking.RibbonXml),
        new("grpData", RibbonControlKind.Group, RibbonLabelSource.Literal, null, false, false, AccessibilityStringBacking.RibbonXml),
        new("spbAddActivity", RibbonControlKind.SplitButton, RibbonLabelSource.None, null, false, false, AccessibilityStringBacking.RibbonXml),
        new("btnAddActivity", RibbonControlKind.Button, RibbonLabelSource.Getter, "AA", true, true, AccessibilityStringBacking.RibbonXml),
        new("mnuAddActivity", RibbonControlKind.Menu, RibbonLabelSource.PrimaryScreentip, null, false, false, AccessibilityStringBacking.RibbonXml),
        new("sepAddActivity", RibbonControlKind.MenuSeparator, RibbonLabelSource.None, null, false, false, AccessibilityStringBacking.RibbonXml),
        new("entAsPlannedActivity", RibbonControlKind.Button, RibbonLabelSource.Getter, "APA", true, true, AccessibilityStringBacking.RibbonXml),
        new("entAsBuiltActivity", RibbonControlKind.Button, RibbonLabelSource.Getter, "ABA", true, true, AccessibilityStringBacking.RibbonXml),
        new("entBaselineActivity", RibbonControlKind.Button, RibbonLabelSource.Getter, "BLA", true, true, AccessibilityStringBacking.RibbonXml),
        new("entCustomActivity", RibbonControlKind.Button, RibbonLabelSource.Getter, "CUA", true, true, AccessibilityStringBacking.RibbonXml),
        new("sepAddActivityEvents", RibbonControlKind.MenuSeparator, RibbonLabelSource.None, null, false, false, AccessibilityStringBacking.RibbonXml),
        new("entDelayEvent", RibbonControlKind.Button, RibbonLabelSource.Getter, "DLY", true, true, AccessibilityStringBacking.RibbonXml),
        new("entCriticalInterval", RibbonControlKind.Button, RibbonLabelSource.Getter, "CRI", true, true, AccessibilityStringBacking.RibbonXml),
        new("sepProcurement", RibbonControlKind.MenuSeparator, RibbonLabelSource.None, null, false, false, AccessibilityStringBacking.RibbonXml),
        new("entAsPlannedProcurement", RibbonControlKind.Button, RibbonLabelSource.Getter, "APP", true, true, AccessibilityStringBacking.RibbonXml),
        new("entAsBuiltProcurement", RibbonControlKind.Button, RibbonLabelSource.Getter, "ABP", true, true, AccessibilityStringBacking.RibbonXml),
        new("entBaselineProcurement", RibbonControlKind.Button, RibbonLabelSource.Getter, "BLP", true, true, AccessibilityStringBacking.RibbonXml),
        new("spbAddMilestone", RibbonControlKind.SplitButton, RibbonLabelSource.None, null, false, false, AccessibilityStringBacking.RibbonXml),
        new("btnAddMilestone", RibbonControlKind.Button, RibbonLabelSource.Getter, "AM", true, true, AccessibilityStringBacking.RibbonXml),
        new("mnuAddMilestone", RibbonControlKind.Menu, RibbonLabelSource.PrimaryScreentip, null, false, false, AccessibilityStringBacking.RibbonXml),
        new("sepAddMilestone", RibbonControlKind.MenuSeparator, RibbonLabelSource.None, null, false, false, AccessibilityStringBacking.RibbonXml),
        new("entAsPlannedMilestone", RibbonControlKind.Button, RibbonLabelSource.Getter, "APM", true, true, AccessibilityStringBacking.RibbonXml),
        new("entAsBuiltMilestone", RibbonControlKind.Button, RibbonLabelSource.Getter, "ABM", true, true, AccessibilityStringBacking.RibbonXml),
        new("entBaselineMilestone", RibbonControlKind.Button, RibbonLabelSource.Getter, "BLM", true, true, AccessibilityStringBacking.RibbonXml),
        new("entCriticalMilestone", RibbonControlKind.Button, RibbonLabelSource.Getter, "CRM", true, true, AccessibilityStringBacking.RibbonXml),
        new("sepAddMilestoneCustom", RibbonControlKind.MenuSeparator, RibbonLabelSource.None, null, false, false, AccessibilityStringBacking.RibbonXml),
        new("entCustomMilestone", RibbonControlKind.Button, RibbonLabelSource.Getter, "CUM", true, true, AccessibilityStringBacking.RibbonXml),
        new("spbAddElements", RibbonControlKind.SplitButton, RibbonLabelSource.None, null, false, false, AccessibilityStringBacking.RibbonXml),
        new("btnAddDelineator", RibbonControlKind.Button, RibbonLabelSource.Getter, "AD", true, true, AccessibilityStringBacking.RibbonXml),
        new("mnuAddElements", RibbonControlKind.Menu, RibbonLabelSource.PrimaryScreentip, null, false, false, AccessibilityStringBacking.RibbonXml),
        new("sepAddElementsMarker", RibbonControlKind.MenuSeparator, RibbonLabelSource.None, null, false, false, AccessibilityStringBacking.RibbonXml),
        new("entDelineator", RibbonControlKind.Button, RibbonLabelSource.Getter, "DEL", true, true, AccessibilityStringBacking.RibbonXml),
        new("sepAddElementsStructure", RibbonControlKind.MenuSeparator, RibbonLabelSource.None, null, false, false, AccessibilityStringBacking.RibbonXml),
        new("entSpacer", RibbonControlKind.Button, RibbonLabelSource.Getter, "SPA", true, true, AccessibilityStringBacking.RibbonXml),
        new("entSplitter", RibbonControlKind.Button, RibbonLabelSource.Getter, "SPL", true, true, AccessibilityStringBacking.RibbonXml),
        new("spbPasteActivities", RibbonControlKind.SplitButton, RibbonLabelSource.None, null, false, false, AccessibilityStringBacking.RibbonXml),
        new("btnPasteActivities", RibbonControlKind.Button, RibbonLabelSource.Literal, "PA", true, true, AccessibilityStringBacking.RibbonXml),
        new("mnuPasteActivities", RibbonControlKind.Menu, RibbonLabelSource.PrimaryScreentip, null, false, false, AccessibilityStringBacking.RibbonXml),
        new("btnPasteWithPreview", RibbonControlKind.Button, RibbonLabelSource.Literal, "PP", true, true, AccessibilityStringBacking.RibbonXml),
        new("sepPasteUndo", RibbonControlKind.MenuSeparator, RibbonLabelSource.None, null, false, false, AccessibilityStringBacking.RibbonXml),
        new("btnUndoPaste", RibbonControlKind.Button, RibbonLabelSource.Literal, "UP", true, true, AccessibilityStringBacking.RibbonXml),
        new("spbColumnVisibility", RibbonControlKind.SplitButton, RibbonLabelSource.None, null, false, false, AccessibilityStringBacking.RibbonXml),
        new("btnColumnVisibilityAll", RibbonControlKind.Button, RibbonLabelSource.Getter, "CA", true, true, AccessibilityStringBacking.RibbonXml),
        new("mnuColumnVisibility", RibbonControlKind.Menu, RibbonLabelSource.PrimaryScreentip, "CO", true, true, AccessibilityStringBacking.RibbonXml),
        new("colType", RibbonControlKind.Button, RibbonLabelSource.Getter, "1", true, true, AccessibilityStringBacking.RibbonXml),
        new("colActivityID", RibbonControlKind.Button, RibbonLabelSource.Getter, "2", true, true, AccessibilityStringBacking.RibbonXml),
        new("colDescription", RibbonControlKind.Button, RibbonLabelSource.Getter, "3", true, true, AccessibilityStringBacking.RibbonXml),
        new("colStart", RibbonControlKind.Button, RibbonLabelSource.Getter, "4", true, true, AccessibilityStringBacking.RibbonXml),
        new("colFinish", RibbonControlKind.Button, RibbonLabelSource.Getter, "5", true, true, AccessibilityStringBacking.RibbonXml),
        new("colDuration", RibbonControlKind.Button, RibbonLabelSource.Getter, "6", true, true, AccessibilityStringBacking.RibbonXml),
        new("btnRemove", RibbonControlKind.Button, RibbonLabelSource.Literal, "X", true, true, AccessibilityStringBacking.RibbonXml),
        new("grpOutline", RibbonControlKind.Group, RibbonLabelSource.Literal, null, false, false, AccessibilityStringBacking.RibbonXml),
        new("boxOutlineRow1", RibbonControlKind.Box, RibbonLabelSource.None, null, false, false, AccessibilityStringBacking.RibbonXml),
        new("btnPromoteToParent", RibbonControlKind.Button, RibbonLabelSource.Literal, "P", true, true, AccessibilityStringBacking.RibbonXml),
        new("btnDemoteToChild", RibbonControlKind.Button, RibbonLabelSource.Literal, "E", true, true, AccessibilityStringBacking.RibbonXml),
        new("boxOutlineRow2", RibbonControlKind.Box, RibbonLabelSource.None, null, false, false, AccessibilityStringBacking.RibbonXml),
        new("btnMoveUp", RibbonControlKind.Button, RibbonLabelSource.Literal, "U", true, true, AccessibilityStringBacking.RibbonXml),
        new("btnMoveDown", RibbonControlKind.Button, RibbonLabelSource.Literal, "N", true, true, AccessibilityStringBacking.RibbonXml),
        new("boxOutlineRow3", RibbonControlKind.Box, RibbonLabelSource.None, null, false, false, AccessibilityStringBacking.RibbonXml),
        new("btnExpandAllGroups", RibbonControlKind.Button, RibbonLabelSource.Literal, "G", true, true, AccessibilityStringBacking.RibbonXml),
        new("btnCollapseAllGroups", RibbonControlKind.Button, RibbonLabelSource.Literal, "C", true, true, AccessibilityStringBacking.RibbonXml),
        new("grpLabels", RibbonControlKind.Group, RibbonLabelSource.Literal, null, false, false, AccessibilityStringBacking.RibbonXml),
        new("boxFormatColumn", RibbonControlKind.Box, RibbonLabelSource.None, null, false, false, AccessibilityStringBacking.RibbonXml),
        new("btnChartTitle", RibbonControlKind.Button, RibbonLabelSource.Literal, "H", true, true, AccessibilityStringBacking.RibbonXml),
        new("boxDescriptionLabel", RibbonControlKind.Box, RibbonLabelSource.None, null, false, false, AccessibilityStringBacking.RibbonXml),
        new("lblDescriptionLabel", RibbonControlKind.LabelControl, RibbonLabelSource.Literal, null, false, false, AccessibilityStringBacking.RibbonXml),
        new("ddnDescriptionLabel", RibbonControlKind.DropDown, RibbonLabelSource.AdjacentLabelControl, "DL", true, true, AccessibilityStringBacking.RibbonXml),
        new("boxDateLabel", RibbonControlKind.Box, RibbonLabelSource.None, null, false, false, AccessibilityStringBacking.RibbonXml),
        new("lblDateLabel", RibbonControlKind.LabelControl, RibbonLabelSource.Literal, null, false, false, AccessibilityStringBacking.RibbonXml),
        new("ddnDateLabel", RibbonControlKind.DropDown, RibbonLabelSource.AdjacentLabelControl, "DT", true, true, AccessibilityStringBacking.RibbonXml),
        new("boxFormatTheme", RibbonControlKind.Box, RibbonLabelSource.None, null, false, false, AccessibilityStringBacking.RibbonXml),
        new("spbThemeSettings", RibbonControlKind.SplitButton, RibbonLabelSource.None, null, false, false, AccessibilityStringBacking.RibbonXml),
        new("btnThemeSettings", RibbonControlKind.Button, RibbonLabelSource.Literal, "T", true, true, AccessibilityStringBacking.RibbonXml),
        new("mnuThemeSettings", RibbonControlKind.Menu, RibbonLabelSource.PrimaryScreentip, null, false, false, AccessibilityStringBacking.RibbonXml),
        new("sty1", RibbonControlKind.ToggleButton, RibbonLabelSource.Getter, "S1", true, true, AccessibilityStringBacking.RibbonXml),
        new("sty2", RibbonControlKind.ToggleButton, RibbonLabelSource.Getter, "S2", true, true, AccessibilityStringBacking.RibbonXml),
        new("sty3", RibbonControlKind.ToggleButton, RibbonLabelSource.Getter, "S3", true, true, AccessibilityStringBacking.RibbonXml),
        new("sty4", RibbonControlKind.ToggleButton, RibbonLabelSource.Getter, "S4", true, true, AccessibilityStringBacking.RibbonXml),
        new("sty5", RibbonControlKind.ToggleButton, RibbonLabelSource.Getter, "S5", true, true, AccessibilityStringBacking.RibbonXml),
        new("sty6", RibbonControlKind.ToggleButton, RibbonLabelSource.Getter, "S6", true, true, AccessibilityStringBacking.RibbonXml),
        new("sty7", RibbonControlKind.ToggleButton, RibbonLabelSource.Getter, "S7", true, true, AccessibilityStringBacking.RibbonXml),
        new("sty8", RibbonControlKind.ToggleButton, RibbonLabelSource.Getter, "S8", true, true, AccessibilityStringBacking.RibbonXml),
        new("sty9", RibbonControlKind.ToggleButton, RibbonLabelSource.Getter, "S9", true, true, AccessibilityStringBacking.RibbonXml),
        new("sty10", RibbonControlKind.ToggleButton, RibbonLabelSource.Getter, "S10", true, true, AccessibilityStringBacking.RibbonXml),
        new("sty11", RibbonControlKind.ToggleButton, RibbonLabelSource.Getter, "S11", true, true, AccessibilityStringBacking.RibbonXml),
        new("sty12", RibbonControlKind.ToggleButton, RibbonLabelSource.Getter, "S12", true, true, AccessibilityStringBacking.RibbonXml),
        new("sty13", RibbonControlKind.ToggleButton, RibbonLabelSource.Getter, "S13", true, true, AccessibilityStringBacking.RibbonXml),
        new("sty14", RibbonControlKind.ToggleButton, RibbonLabelSource.Getter, "S14", true, true, AccessibilityStringBacking.RibbonXml),
        new("sty15", RibbonControlKind.ToggleButton, RibbonLabelSource.Getter, "S15", true, true, AccessibilityStringBacking.RibbonXml),
        new("sty16", RibbonControlKind.ToggleButton, RibbonLabelSource.Getter, "S16", true, true, AccessibilityStringBacking.RibbonXml),
        new("sty17", RibbonControlKind.ToggleButton, RibbonLabelSource.Getter, "S17", true, true, AccessibilityStringBacking.RibbonXml),
        new("sty18", RibbonControlKind.ToggleButton, RibbonLabelSource.Getter, "S18", true, true, AccessibilityStringBacking.RibbonXml),
        new("sty19", RibbonControlKind.ToggleButton, RibbonLabelSource.Getter, "S19", true, true, AccessibilityStringBacking.RibbonXml),
        new("sty20", RibbonControlKind.ToggleButton, RibbonLabelSource.Getter, "S20", true, true, AccessibilityStringBacking.RibbonXml),
        new("grpPlotArea", RibbonControlKind.Group, RibbonLabelSource.Literal, null, false, false, AccessibilityStringBacking.RibbonXml),
        new("boxChartDates", RibbonControlKind.Box, RibbonLabelSource.None, null, false, false, AccessibilityStringBacking.RibbonXml),
        new("boxPlotStart", RibbonControlKind.Box, RibbonLabelSource.None, null, false, false, AccessibilityStringBacking.RibbonXml),
        new("lblPlotStartDate", RibbonControlKind.LabelControl, RibbonLabelSource.Literal, null, false, false, AccessibilityStringBacking.RibbonXml),
        new("edtPlotStartDate", RibbonControlKind.EditBox, RibbonLabelSource.AdjacentLabelControl, "SD", true, true, AccessibilityStringBacking.RibbonXml),
        new("btnPlotStartCalendar", RibbonControlKind.Button, RibbonLabelSource.Literal, "SC", true, true, AccessibilityStringBacking.RibbonXml),
        new("chkPlotStartAuto", RibbonControlKind.CheckBox, RibbonLabelSource.Literal, "SA", true, true, AccessibilityStringBacking.RibbonXml),
        new("boxPlotFinish", RibbonControlKind.Box, RibbonLabelSource.None, null, false, false, AccessibilityStringBacking.RibbonXml),
        new("lblPlotFinishDate", RibbonControlKind.LabelControl, RibbonLabelSource.Literal, null, false, false, AccessibilityStringBacking.RibbonXml),
        new("edtPlotFinishDate", RibbonControlKind.EditBox, RibbonLabelSource.AdjacentLabelControl, "FD", true, true, AccessibilityStringBacking.RibbonXml),
        new("btnPlotFinishCalendar", RibbonControlKind.Button, RibbonLabelSource.Literal, "FC", true, true, AccessibilityStringBacking.RibbonXml),
        new("chkPlotFinishAuto", RibbonControlKind.CheckBox, RibbonLabelSource.Literal, "FA", true, true, AccessibilityStringBacking.RibbonXml),
        new("boxPlotTimeScale", RibbonControlKind.Box, RibbonLabelSource.None, null, false, false, AccessibilityStringBacking.RibbonXml),
        new("lblPlotTimeScale", RibbonControlKind.LabelControl, RibbonLabelSource.Literal, null, false, false, AccessibilityStringBacking.RibbonXml),
        new("ddnPlotTimeScale", RibbonControlKind.DropDown, RibbonLabelSource.AdjacentLabelControl, "K", true, true, AccessibilityStringBacking.RibbonXml),
        new("boxChartSize", RibbonControlKind.Box, RibbonLabelSource.None, null, false, false, AccessibilityStringBacking.RibbonXml),
        new("boxSizePreset", RibbonControlKind.Box, RibbonLabelSource.None, null, false, false, AccessibilityStringBacking.RibbonXml),
        new("spbSize", RibbonControlKind.SplitButton, RibbonLabelSource.None, null, false, false, AccessibilityStringBacking.RibbonXml),
        new("btnSizeSetup", RibbonControlKind.Button, RibbonLabelSource.Getter, "SU", true, true, AccessibilityStringBacking.RibbonXml),
        new("mnuSize", RibbonControlKind.Menu, RibbonLabelSource.PrimaryScreentip, null, false, false, AccessibilityStringBacking.RibbonXml),
        new("A4Portrait", RibbonControlKind.Button, RibbonLabelSource.Literal, "ZP", true, true, AccessibilityStringBacking.RibbonXml),
        new("A4Landscape", RibbonControlKind.Button, RibbonLabelSource.Literal, "ZL", true, true, AccessibilityStringBacking.RibbonXml),
        new("Presentation16x9", RibbonControlKind.Button, RibbonLabelSource.Literal, "Z9", true, true, AccessibilityStringBacking.RibbonXml),
        new("Presentation4x3", RibbonControlKind.Button, RibbonLabelSource.Literal, "Z4", true, true, AccessibilityStringBacking.RibbonXml),
        new("sepSizeCustom", RibbonControlKind.MenuSeparator, RibbonLabelSource.None, null, false, false, AccessibilityStringBacking.RibbonXml),
        new("SizeCustom", RibbonControlKind.Button, RibbonLabelSource.Literal, "ZC", true, true, AccessibilityStringBacking.RibbonXml),
        new("boxMargin", RibbonControlKind.Box, RibbonLabelSource.None, null, false, false, AccessibilityStringBacking.RibbonXml),
        new("spbMargin", RibbonControlKind.SplitButton, RibbonLabelSource.None, null, false, false, AccessibilityStringBacking.RibbonXml),
        new("btnMarginSetup", RibbonControlKind.Button, RibbonLabelSource.Getter, "MU", true, true, AccessibilityStringBacking.RibbonXml),
        new("mnuMargin", RibbonControlKind.Menu, RibbonLabelSource.PrimaryScreentip, null, false, false, AccessibilityStringBacking.RibbonXml),
        new("Narrow", RibbonControlKind.Button, RibbonLabelSource.Literal, "MA", true, true, AccessibilityStringBacking.RibbonXml),
        new("Normal", RibbonControlKind.Button, RibbonLabelSource.Literal, "MO", true, true, AccessibilityStringBacking.RibbonXml),
        new("Wide", RibbonControlKind.Button, RibbonLabelSource.Literal, "MW", true, true, AccessibilityStringBacking.RibbonXml),
        new("sepMarginCustom", RibbonControlKind.MenuSeparator, RibbonLabelSource.None, null, false, false, AccessibilityStringBacking.RibbonXml),
        new("Custom", RibbonControlKind.Button, RibbonLabelSource.Literal, "MX", true, true, AccessibilityStringBacking.RibbonXml),
        new("boxPlotReadouts", RibbonControlKind.Box, RibbonLabelSource.None, null, false, false, AccessibilityStringBacking.RibbonXml),
        new("lblPlotWidth", RibbonControlKind.LabelControl, RibbonLabelSource.Getter, null, false, false, AccessibilityStringBacking.RibbonXml),
        new("lblPlotHeight", RibbonControlKind.LabelControl, RibbonLabelSource.Getter, null, false, false, AccessibilityStringBacking.RibbonXml),
        new("spbDurationMode", RibbonControlKind.SplitButton, RibbonLabelSource.None, null, false, false, AccessibilityStringBacking.RibbonXml),
        new("btnDurationMode", RibbonControlKind.Button, RibbonLabelSource.Getter, "DU", true, true, AccessibilityStringBacking.RibbonXml),
        new("mnuDurationMode", RibbonControlKind.Menu, RibbonLabelSource.PrimaryScreentip, null, false, false, AccessibilityStringBacking.RibbonXml),
        new("btnDurationCalendar", RibbonControlKind.ToggleButton, RibbonLabelSource.Literal, "DA", true, true, AccessibilityStringBacking.RibbonXml),
        new("btnDurationWorking", RibbonControlKind.ToggleButton, RibbonLabelSource.Literal, "DW", true, true, AccessibilityStringBacking.RibbonXml),
        new("btnWorkDaySettings", RibbonControlKind.Button, RibbonLabelSource.Literal, "WD", true, true, AccessibilityStringBacking.RibbonXml),
        new("grpSheet", RibbonControlKind.Group, RibbonLabelSource.Literal, null, false, false, AccessibilityStringBacking.RibbonXml),
        new("spbRefresh", RibbonControlKind.SplitButton, RibbonLabelSource.None, null, false, false, AccessibilityStringBacking.RibbonXml),
        new("btnRefreshSheet", RibbonControlKind.Button, RibbonLabelSource.Literal, "F", true, true, AccessibilityStringBacking.RibbonXml),
        new("mnuRefresh", RibbonControlKind.Menu, RibbonLabelSource.PrimaryScreentip, null, false, false, AccessibilityStringBacking.RibbonXml),
        new("btnToggleAutoRefresh", RibbonControlKind.ToggleButton, RibbonLabelSource.Getter, "AT", true, true, AccessibilityStringBacking.RibbonXml),
        new("boxSheetStack", RibbonControlKind.Box, RibbonLabelSource.None, null, false, false, AccessibilityStringBacking.RibbonXml),
        new("btnWarnings", RibbonControlKind.Button, RibbonLabelSource.Literal, "WN", true, true, AccessibilityStringBacking.RibbonXml),
        new("btnToggleCellLock", RibbonControlKind.ToggleButton, RibbonLabelSource.Getter, "CL", true, true, AccessibilityStringBacking.RibbonXml),
        new("btnToggleChartLock", RibbonControlKind.ToggleButton, RibbonLabelSource.Getter, "LK", true, true, AccessibilityStringBacking.RibbonXml),
        new("spbFix", RibbonControlKind.SplitButton, RibbonLabelSource.None, null, false, false, AccessibilityStringBacking.RibbonXml),
        new("btnRepairConfig", RibbonControlKind.Button, RibbonLabelSource.Literal, "R", true, true, AccessibilityStringBacking.RibbonXml),
        new("mnuFix", RibbonControlKind.Menu, RibbonLabelSource.PrimaryScreentip, null, false, false, AccessibilityStringBacking.RibbonXml),
        new("btnValidateSheet", RibbonControlKind.Button, RibbonLabelSource.Literal, "QV", true, true, AccessibilityStringBacking.RibbonXml),
        new("btnDuplicateChart", RibbonControlKind.Button, RibbonLabelSource.Literal, "DC", true, true, AccessibilityStringBacking.RibbonXml),
        new("grpExport", RibbonControlKind.Group, RibbonLabelSource.Literal, null, false, false, AccessibilityStringBacking.RibbonXml),
        new("spbCopySend", RibbonControlKind.SplitButton, RibbonLabelSource.None, null, false, false, AccessibilityStringBacking.RibbonXml),
        new("btnCopyEditable", RibbonControlKind.Button, RibbonLabelSource.Literal, "CP", true, true, AccessibilityStringBacking.RibbonXml),
        new("mnuCopySend", RibbonControlKind.Menu, RibbonLabelSource.PrimaryScreentip, null, false, false, AccessibilityStringBacking.RibbonXml),
        new("btnSendToPowerPoint", RibbonControlKind.Button, RibbonLabelSource.Literal, "SP", true, true, AccessibilityStringBacking.RibbonXml),
        new("spbExportPng", RibbonControlKind.SplitButton, RibbonLabelSource.None, null, false, false, AccessibilityStringBacking.RibbonXml),
        new("btnExportPng", RibbonControlKind.Button, RibbonLabelSource.Getter, "PE", true, true, AccessibilityStringBacking.RibbonXml),
        new("mnuExportPng", RibbonControlKind.Menu, RibbonLabelSource.PrimaryScreentip, null, false, false, AccessibilityStringBacking.RibbonXml),
        new("btnExportPngTargetClipboard", RibbonControlKind.ToggleButton, RibbonLabelSource.Literal, "PC", true, true, AccessibilityStringBacking.RibbonXml),
        new("btnExportPngTargetFile", RibbonControlKind.ToggleButton, RibbonLabelSource.Literal, "PF", true, true, AccessibilityStringBacking.RibbonXml),
        new("grpDiagnostics", RibbonControlKind.Group, RibbonLabelSource.Literal, null, false, false, AccessibilityStringBacking.RibbonXml),
        new("btnDiagnostics", RibbonControlKind.Button, RibbonLabelSource.Literal, "D", true, true, AccessibilityStringBacking.RibbonXml),
        new("btnOpenLog", RibbonControlKind.Button, RibbonLabelSource.Literal, "L", true, true, AccessibilityStringBacking.RibbonXml),
    ];

    [Fact]
    public void Every_actionable_control_declares_exactly_one_keytip()
    {
        XDocument doc = XDocument.Parse(RibbonXml());
        List<string> offenders = [];

        foreach (XElement control in doc.Descendants().Where(element => IsActionable(element.Name.LocalName)))
        {
            bool hasStatic = HasText(control, "keytip");
            bool hasDynamic = HasText(control, "getKeyTip");
            if (hasStatic == hasDynamic)
            {
                offenders.Add(
                    $"{Id(control)} (static={hasStatic}, dynamic={hasDynamic})");
            }
        }

        Assert.True(
            offenders.Count == 0,
            "Actionable controls must declare exactly one keytip form: " + string.Join(", ", offenders));
    }

    [Fact]
    public void Every_actionable_control_declares_a_screentip()
    {
        XDocument doc = XDocument.Parse(RibbonXml());
        List<string> offenders =
        [
            .. doc.Descendants()
                .Where(element => IsActionable(element.Name.LocalName))
                .Where(element => !HasText(element, "screentip") && !HasText(element, "getScreentip"))
                .Select(Id),
        ];

        Assert.Empty(offenders);
    }

    [Fact]
    public void Every_actionable_control_declares_a_supertip()
    {
        XDocument doc = XDocument.Parse(RibbonXml());
        List<string> offenders =
        [
            .. doc.Descendants()
                .Where(element => IsActionable(element.Name.LocalName))
                .Where(element => !HasText(element, "supertip") && !HasText(element, "getSupertip"))
                .Select(Id),
        ];

        Assert.Empty(offenders);
    }

    [Fact]
    public void Every_control_declares_a_label_getLabel_or_an_adjacent_labelControl()
    {
        XDocument doc = XDocument.Parse(RibbonXml());
        List<string> offenders = [];

        foreach (XElement element in doc.Descendants().Where(element => KindOf(element) is not null))
        {
            RibbonLabelSource source = LabelSource(element);
            string kind = element.Name.LocalName;
            bool satisfied = kind switch
            {
                "button" or "toggleButton" or "dropDown" or "editBox" or "checkBox" => source
                    is not RibbonLabelSource.None,
                "labelControl" => source is RibbonLabelSource.Literal or RibbonLabelSource.Getter,
                "menu" => source is not RibbonLabelSource.None,
                _ => true,
            };

            if (!satisfied)
            {
                offenders.Add($"{Id(element)} ({kind}, {source})");
            }
        }

        Assert.Empty(offenders);
    }

    [Fact]
    public void Keytips_are_unique_in_ordinal_order()
    {
        List<string> duplicates = DuplicateKeytips(DeriveInventory(RibbonXml()));

        Assert.Empty(duplicates);
    }

    [Fact]
    public void The_keytip_uniqueness_check_names_both_controls_of_a_duplicate()
    {
        // Positive control: giving Open log the Diagnostics keytip must report both ids, in
        // ordinal keytip order, rather than silently keeping the first.
        string mutated = ReplaceAttribute(RibbonXml(), "btnOpenLog", "keytip", "D");

        List<string> duplicates = DuplicateKeytips(DeriveInventory(mutated));

        string line = Assert.Single(duplicates);
        Assert.Contains("D:", line, StringComparison.Ordinal);
        Assert.Contains("btnDiagnostics", line, StringComparison.Ordinal);
        Assert.Contains("btnOpenLog", line, StringComparison.Ordinal);
    }

    [Fact]
    public void The_pinned_inventory_equals_the_ribbon_document_control_set()
    {
        List<RibbonInventoryEntry> actual = DeriveInventory(RibbonXml());
        InventoryDifference difference = Compare(PinnedInventory, actual);

        Assert.True(difference.IsEmpty, difference.ToString());
        Assert.Equal(PinnedInventory, actual);
    }

    [Fact]
    public void The_pinned_inventory_comparison_reports_an_added_control()
    {
        // Positive control: a control added to the XML without the matching pin must be named,
        // so the equality fact cannot pass by deriving both sides from the same document.
        List<RibbonInventoryEntry> actual = DeriveInventory(AddPlantedButton(RibbonXml()));
        InventoryDifference difference = Compare(PinnedInventory, actual);

        Assert.False(difference.IsEmpty);
        Assert.Contains("btnPlantedAccessibility", difference.Added, StringComparer.Ordinal);
        Assert.Empty(difference.Removed);
    }

    [Fact]
    public void Every_button_and_splitButton_primary_declares_an_accessible_label()
    {
        XDocument doc = XDocument.Parse(RibbonXml());

        List<string> unlabelledButtons =
        [
            .. doc.Descendants()
                .Where(element => element.Name.LocalName == "button")
                .Where(element => !HasText(element, "label") && !HasText(element, "getLabel"))
                .Select(Id),
        ];
        Assert.Empty(unlabelledButtons);

        List<string> unlabelledPrimaries = [];
        foreach (XElement split in doc.Descendants().Where(element => element.Name.LocalName == "splitButton"))
        {
            XElement? primary = split.Elements()
                .FirstOrDefault(element => element.Name.LocalName is "button" or "toggleButton");
            if (primary is null
                || (!HasText(primary, "label") && !HasText(primary, "getLabel")))
            {
                unlabelledPrimaries.Add(Id(split));
            }
        }

        Assert.Empty(unlabelledPrimaries);
    }

    [Fact]
    public void No_ribbon_label_screentip_or_supertip_contains_a_network_link()
    {
        List<string> offenders = NetworkLinkOffenders(RibbonXml());

        Assert.Empty(offenders);
    }

    [Fact]
    public void The_network_link_scan_catches_a_planted_https_token()
    {
        // Positive control: the scanner must catch a link in a user-facing string, or the
        // offline fact above could pass because it scans nothing.
        const string Fixture = """
            <customUI xmlns="http://schemas.microsoft.com/office/2009/07/customui">
              <ribbon><tabs><tab id="tabFixture">
                <group id="grpFixture">
                  <button id="btnPlantedLink" label="Help" screentip="Open help"
                          supertip="See https://example.invalid/help for details."/>
                </group>
              </tab></tabs></ribbon>
            </customUI>
            """;

        List<string> offenders = NetworkLinkOffenders(Fixture);

        Assert.Contains("btnPlantedLink.supertip", offenders, StringComparer.Ordinal);
    }

    [Fact]
    public void The_inventory_records_the_backing_of_every_entry()
    {
        List<RibbonInventoryEntry> entries = DeriveInventory(RibbonXml());

        Assert.NotEmpty(entries);
        Assert.All(
            entries,
            entry =>
            {
                Assert.True(Enum.IsDefined(entry.Backing), $"{entry.Id} has no recorded backing.");
                Assert.Equal(AccessibilityStringBacking.RibbonXml, entry.Backing);
            });
        Assert.Equal(
            [AccessibilityStringBacking.RibbonXml],
            entries.Select(entry => entry.Backing).Distinct().ToArray());
        Assert.All(
            PinnedInventory,
            entry => Assert.Equal(AccessibilityStringBacking.RibbonXml, entry.Backing));
    }

    /// <summary>The RibbonX document Excel receives, never the file on disk.</summary>
    /// <returns>The embedded document.</returns>
    private static string RibbonXml() => Ribbon.GetCustomUI(WorkbookRibbonId)!;

    /// <summary>Derives the ordered inventory from the document, not from the pin.</summary>
    /// <param name="xml">The RibbonX document.</param>
    /// <returns>One entry per id-bearing control, in document order.</returns>
    private static List<RibbonInventoryEntry> DeriveInventory(string xml)
    {
        XDocument doc = XDocument.Parse(xml);
        List<RibbonInventoryEntry> entries = [];

        foreach (XElement element in doc.Descendants())
        {
            RibbonControlKind? kind = KindOf(element);
            string? id = (string?)element.Attribute("id");
            if (kind is null || string.IsNullOrWhiteSpace(id))
            {
                continue;
            }

            entries.Add(new RibbonInventoryEntry(
                id,
                kind.Value,
                LabelSource(element),
                (string?)element.Attribute("keytip"),
                HasText(element, "screentip") || HasText(element, "getScreentip"),
                HasText(element, "supertip") || HasText(element, "getSupertip"),
                AccessibilityStringBacking.RibbonXml));
        }

        return entries;
    }

    /// <summary>Maps a RibbonX element to its inventory kind; null means not a control.</summary>
    /// <param name="element">The element to classify.</param>
    /// <returns>The kind, or null for <c>item</c> and unknown elements.</returns>
    private static RibbonControlKind? KindOf(XElement element) => element.Name.LocalName switch
    {
        "tab" => RibbonControlKind.Tab,
        "group" => RibbonControlKind.Group,
        "box" => RibbonControlKind.Box,
        "splitButton" => RibbonControlKind.SplitButton,
        "menu" => RibbonControlKind.Menu,
        "menuSeparator" => RibbonControlKind.MenuSeparator,
        "labelControl" => RibbonControlKind.LabelControl,
        "button" => RibbonControlKind.Button,
        "toggleButton" => RibbonControlKind.ToggleButton,
        "dropDown" => RibbonControlKind.DropDown,
        "editBox" => RibbonControlKind.EditBox,
        "checkBox" => RibbonControlKind.CheckBox,
        _ => null,
    };

    /// <summary>The guide's label-source rule, applied in one place.</summary>
    /// <param name="element">The control to classify.</param>
    /// <returns>Where its accessible name comes from.</returns>
    private static RibbonLabelSource LabelSource(XElement element)
    {
        if (HasText(element, "getLabel"))
        {
            return RibbonLabelSource.Getter;
        }

        if (HasText(element, "label"))
        {
            return RibbonLabelSource.Literal;
        }

        if (IsActionable(element.Name.LocalName)
            && element.ElementsBeforeSelf().LastOrDefault()?.Name.LocalName == "labelControl")
        {
            return RibbonLabelSource.AdjacentLabelControl;
        }

        if (element.Name.LocalName == "menu"
            && element.Parent?.Name.LocalName == "splitButton")
        {
            XElement? primary = element.Parent.Elements()
                .FirstOrDefault(child => child.Name.LocalName is "button" or "toggleButton");
            if (primary is not null && HasText(primary, "screentip"))
            {
                return RibbonLabelSource.PrimaryScreentip;
            }
        }

        return RibbonLabelSource.None;
    }

    /// <summary>Whether an element is one of the five actionable control kinds.</summary>
    /// <param name="localName">The element's local name.</param>
    /// <returns><see langword="true"/> for an actionable control.</returns>
    private static bool IsActionable(string localName) =>
        localName is "button" or "toggleButton" or "dropDown" or "editBox" or "checkBox";

    /// <summary>Whether an attribute is present and carries non-whitespace text.</summary>
    /// <param name="element">The element to inspect.</param>
    /// <param name="attributeName">The attribute name.</param>
    /// <returns><see langword="true"/> when the attribute declares text.</returns>
    private static bool HasText(XElement element, string attributeName) =>
        !string.IsNullOrWhiteSpace((string?)element.Attribute(attributeName));

    /// <summary>The control id, or a marker when the document is already invalid.</summary>
    /// <param name="element">The control.</param>
    /// <returns>The id used in failure messages.</returns>
    private static string Id(XElement element) =>
        (string?)element.Attribute("id") ?? "(missing id)";

    /// <summary>Every keytip declared by more than one entry, in ordinal keytip order.</summary>
    /// <param name="entries">The inventory to scan.</param>
    /// <returns>One line per duplicate, naming both controls.</returns>
    private static List<string> DuplicateKeytips(IEnumerable<RibbonInventoryEntry> entries) =>
    [
        .. entries
            .Where(entry => !string.IsNullOrWhiteSpace(entry.Keytip))
            .GroupBy(entry => entry.Keytip!, StringComparer.Ordinal)
            .Where(group => group.Count() > 1)
            .OrderBy(group => group.Key, StringComparer.Ordinal)
            .Select(group => group.Key + ": " + string.Join(
                ", ",
                group.Select(entry => entry.Id).Order(StringComparer.Ordinal))),
    ];

    /// <summary>Compares the pinned inventory to the document-derived one.</summary>
    /// <param name="pinned">The pinned expected set.</param>
    /// <param name="actual">The document-derived set.</param>
    /// <returns>The added, removed, changed and order mismatches.</returns>
    private static InventoryDifference Compare(
        IReadOnlyList<RibbonInventoryEntry> pinned,
        IReadOnlyList<RibbonInventoryEntry> actual)
    {
        HashSet<string> pinnedIds = [.. pinned.Select(entry => entry.Id)];
        HashSet<string> actualIds = [.. actual.Select(entry => entry.Id)];

        List<string> added =
        [
            .. actualIds.Except(pinnedIds, StringComparer.Ordinal).Order(StringComparer.Ordinal),
        ];
        List<string> removed =
        [
            .. pinnedIds.Except(actualIds, StringComparer.Ordinal).Order(StringComparer.Ordinal),
        ];
        List<string> changed =
        [
            .. pinned
                .Join(
                    actual,
                    entry => entry.Id,
                    entry => entry.Id,
                    (left, right) => (Left: left, Right: right),
                    StringComparer.Ordinal)
                .Where(pair => pair.Left != pair.Right)
                .Select(pair => pair.Left.Id)
                .Order(StringComparer.Ordinal),
        ];
        bool ordered = pinned
            .Select(entry => entry.Id)
            .SequenceEqual(actual.Select(entry => entry.Id), StringComparer.Ordinal);

        return new InventoryDifference(added, removed, changed, ordered);
    }

    /// <summary>Finds every user-facing string that carries an http(s) link.</summary>
    /// <param name="xml">The document to scan.</param>
    /// <returns>Offending <c>id.attribute</c> pairs.</returns>
    private static List<string> NetworkLinkOffenders(string xml)
    {
        XDocument doc = XDocument.Parse(xml);
        List<string> offenders = [];

        foreach (XElement element in doc.Descendants())
        {
            foreach (string attributeName in UserFacingTextAttributes)
            {
                string? value = (string?)element.Attribute(attributeName);
                if (value is not null
                    && (value.Contains("http://", StringComparison.OrdinalIgnoreCase)
                        || value.Contains("https://", StringComparison.OrdinalIgnoreCase)))
                {
                    offenders.Add(Id(element) + "." + attributeName);
                }
            }
        }

        return offenders;
    }

    /// <summary>Replaces one attribute on one id-bearing element.</summary>
    /// <param name="xml">The source document.</param>
    /// <param name="id">The element id.</param>
    /// <param name="attributeName">The attribute to replace.</param>
    /// <param name="value">The new value.</param>
    /// <returns>The mutated document.</returns>
    private static string ReplaceAttribute(string xml, string id, string attributeName, string value)
    {
        XDocument doc = XDocument.Parse(xml);
        XElement element = Assert.Single(
            doc.Descendants(),
            candidate => (string?)candidate.Attribute("id") == id);
        element.SetAttributeValue(attributeName, value);
        return doc.ToString(SaveOptions.DisableFormatting);
    }

    /// <summary>Adds one complete control to the Data group, without adding it to the pin.</summary>
    /// <param name="xml">The source document.</param>
    /// <returns>The mutated document.</returns>
    private static string AddPlantedButton(string xml)
    {
        const string PlantedId = "btnPlantedAccessibility";
        XDocument doc = XDocument.Parse(xml);
        XNamespace ns = doc.Root!.Name.Namespace;
        XElement data = Assert.Single(
            doc.Descendants(ns + "group"),
            element => (string?)element.Attribute("id") == "grpData");

        data.Add(new XElement(
            ns + "button",
            new XAttribute("id", PlantedId),
            new XAttribute("label", "Planted control"),
            new XAttribute("keytip", "ZZ"),
            new XAttribute("screentip", "Planted screentip"),
            new XAttribute("supertip", "Planted supertip"),
            new XAttribute("onAction", "OnInitialiseSheetClick")));

        return doc.ToString(SaveOptions.DisableFormatting);
    }
}

/// <summary>The control kinds the R9.5 inventory covers.</summary>
internal enum RibbonControlKind
{
    Tab,
    Group,
    Box,
    SplitButton,
    Menu,
    MenuSeparator,
    LabelControl,
    Button,
    ToggleButton,
    DropDown,
    EditBox,
    CheckBox,
}

/// <summary>Where a control's accessible name comes from.</summary>
internal enum RibbonLabelSource
{
    None,
    Literal,
    Getter,
    AdjacentLabelControl,
    PrimaryScreentip,
}

/// <summary>
/// The recorded backing of one user-facing string. The ribbon inventory only ever claims
/// <see cref="RibbonXml"/>; the error-surface inventory records the C# constant, C# literal,
/// translated message and Core message alternatives.
/// </summary>
internal enum AccessibilityStringBacking
{
    Unknown,
    RibbonXml,
    CSharpConstant,
    CSharpLiteral,
    TranslatedMessage,
    CoreMessage,
}

/// <summary>One immutable accessibility inventory entry.</summary>
/// <param name="Id">The RibbonX control id.</param>
/// <param name="Kind">The control kind.</param>
/// <param name="LabelSource">Where the accessible name comes from.</param>
/// <param name="Keytip">The static keytip, or null when none is declared.</param>
/// <param name="HasScreentip">Whether a static or dynamic screentip is declared.</param>
/// <param name="HasSupertip">Whether a static or dynamic supertip is declared.</param>
/// <param name="Backing">The recorded backing of the user-facing strings.</param>
internal sealed record RibbonInventoryEntry(
    string Id,
    RibbonControlKind Kind,
    RibbonLabelSource LabelSource,
    string? Keytip,
    bool HasScreentip,
    bool HasSupertip,
    AccessibilityStringBacking Backing);

/// <summary>The differences between the pinned and document-derived inventories.</summary>
/// <param name="Added">Ids present only in the document.</param>
/// <param name="Removed">Ids present only in the pin.</param>
/// <param name="Changed">Ids whose recorded fields differ.</param>
/// <param name="Ordered">Whether the two id sequences are equal in document order.</param>
internal sealed record InventoryDifference(
    IReadOnlyList<string> Added,
    IReadOnlyList<string> Removed,
    IReadOnlyList<string> Changed,
    bool Ordered)
{
    /// <summary>Whether the two inventories agree in content and order.</summary>
    internal bool IsEmpty =>
        Added.Count == 0 && Removed.Count == 0 && Changed.Count == 0 && Ordered;

    /// <inheritdoc/>
    public override string ToString() =>
        "added=[" + string.Join(", ", Added) + "] "
        + "removed=[" + string.Join(", ", Removed) + "] "
        + "changed=[" + string.Join(", ", Changed) + "] "
        + "ordered=" + Ordered;
}
