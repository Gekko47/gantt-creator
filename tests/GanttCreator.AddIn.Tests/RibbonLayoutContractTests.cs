using System.Xml.Linq;
using static GanttCreator.AddIn.Tests.RibbonTestSupport;

namespace GanttCreator.AddIn.Tests;

/// <summary>
/// The R5.27 layout contract: the reshape may move controls between groups and into
/// menus, but it may not remove a command, rename a command id or callback, or change a
/// gate attribute.
/// </summary>
/// <remarks>
/// <para>
/// Every fact here parses <see cref="GanttRibbon.GetCustomUI"/> — the string Excel
/// receives — never the file on disk, so a resource-wiring regression is caught too.
/// </para>
/// <para>
/// The baselines are the command-bearing id set, the two callback-name sets, the gate map
/// and the group set. The positive controls below prove each check reports a violation
/// instead of passing vacuously.
/// </para>
/// </remarks>
[Collection("diagnostics-service")]
public sealed class RibbonLayoutContractTests
{
    /// <summary>
    /// The 100 command-bearing ids. Every <c>button</c>, <c>toggleButton</c>,
    /// <c>dropDown</c>, <c>editBox</c> and <c>checkBox</c> in the document, including menu
    /// rows and split primaries. Layout containers (boxes, menus, splitButtons, separators,
    /// labelControls) are deliberately excluded, and there is no <c>gallery</c> element:
    /// R5.27 increment 3 made every preset and style list a bank of plain rows.
    /// </summary>
    private static readonly string[] ExpectedCommandIds =
    [
        "btnInitialiseSheet",

        "btnAddActivity",
        "entAsPlannedActivity",
        "entAsBuiltActivity",
        "entBaselineActivity",
        "entCustomActivity",
        "entDelayEvent",
        "entCriticalInterval",
        "entAsPlannedProcurement",
        "entAsBuiltProcurement",
        "entBaselineProcurement",
        "btnAddMilestone",
        "entAsPlannedMilestone",
        "entAsBuiltMilestone",
        "entBaselineMilestone",
        "entCriticalMilestone",
        "entCustomMilestone",
        "btnAddDelineator",
        "entDelineator",
        "entSpacer",
        "entSplitter",
        "btnPasteActivities",
        "btnPasteWithPreview",
        "btnUndoPaste",
        "btnColumnVisibilityAll",
        "colType",
        "colActivityID",
        "colDescription",
        "colStart",
        "colFinish",
        "colDuration",
        "btnRemove",

        "btnPromoteToParent",
        "btnDemoteToChild",
        "btnMoveUp",
        "btnMoveDown",
        "btnExpandAllGroups",
        "btnCollapseAllGroups",

        "btnChartTitle",
        "btnThemeSettings",
        "sty1", "sty2", "sty3", "sty4", "sty5",
        "sty6", "sty7", "sty8", "sty9", "sty10",
        "sty11", "sty12", "sty13", "sty14", "sty15",
        "sty16", "sty17", "sty18", "sty19", "sty20",
        "ddnDescriptionLabel",
        "ddnDateLabel",

        "edtPlotStartDate",
        "btnPlotStartCalendar",
        "chkPlotStartAuto",
        "edtPlotFinishDate",
        "btnPlotFinishCalendar",
        "chkPlotFinishAuto",
        "ddnPlotTimeScale",
        "A4Portrait", "A4Landscape", "Presentation16x9", "Presentation4x3", "SizeCustom",
        "btnSizeSetup",
        "Narrow", "Normal", "Wide", "Custom",
        "btnMarginSetup",
        "btnDurationMode",
        "btnDurationCalendar",
        "btnDurationWorking",
        "btnWorkDaySettings",

        "btnRefreshSheet",
        "btnToggleAutoRefresh",
        "btnWarnings",
        "btnToggleCellLock",
        "btnToggleChartLock",
        "btnDuplicateChart",
        "btnRepairConfig",
        "btnValidateSheet",

        "btnCopyEditable",
        "btnSendToPowerPoint",
        "btnExportPng",
        "btnExportPngTargetClipboard",
        "btnExportPngTargetFile",

        "btnDiagnostics",
        "btnOpenLog",
    ];

    /// <summary>The 46 distinct <c>onAction</c> names in the document.</summary>
    private static readonly string[] ExpectedOnActionNames =
    [
        "OnInitialiseSheetClick",
        "OnAddActivityClick",
        "OnAddMilestoneClick",
        "OnAddDelineatorClick",
        "OnAddEntityClick",
        "OnPasteActivitiesClick",
        "OnPasteWithPreviewClick",
        "OnUndoPasteClick",
        "OnRemoveClick",
        "OnPromoteToParentClick",
        "OnDemoteToChildClick",
        "OnMoveUpClick",
        "OnMoveDownClick",
        "OnExpandAllGroupsClick",
        "OnCollapseAllGroupsClick",
        "OnColumnVisibilityToggle",
        "OnColumnVisibilityToggleAll",
        "OnChartTitleClick",
        "OnThemeSettingsClick",
        "OnDescriptionLabelChange",
        "OnDateLabelChange",
        "OnPlotStartAutoClick",
        "OnPlotFinishAutoClick",
        "OnPlotStartCalendarClick",
        "OnPlotFinishCalendarClick",
        "OnTimeScaleChange",
        "OnDurationModePrimaryClick",
        "OnDurationModeClick",
        "OnWorkdaySettingsClick",
        // R5.27 increment 3: the two page-setup primaries share this 1-argument handler,
        // and the size/margin preset rows share OnPresetRowPick. OnSizeChange and
        // OnMarginChange stay callable but have no XML binding; the style rows replaced
        // OnCustomStyleChange with OnCustomStyleRowPick.
        "OnPageSetupClick",
        "OnPresetRowPick",
        "OnCustomStyleRowPick",
        "OnRefreshSheetClick",
        "OnToggleAutoRefreshClick",
        "OnWarningsClick",
        "OnToggleCellLockClick",
        "OnToggleChartLockClick",
        "OnDuplicateChartClick",
        "OnRepairConfigClick",
        "OnValidateSheetClick",
        "OnCopyEditableClick",
        "OnSendToPowerPointClick",
        "OnExportPngClick",
        "OnExportPngTargetClick",
        "OnDiagnosticsClick",
        "OnOpenLogClick",
    ];

    /// <summary>
    /// The two distinct <c>onChange</c> commit callbacks, one per remaining edit box (the
    /// two plot-date boxes). The size and margin edit boxes retired with their controls in
    /// increment 3, so their commit callbacks are gone with them. They are a different
    /// attribute with a different signature, so they are pinned separately: a count that
    /// mixed the two sets is how the first draft of this contract shipped a wrong total.
    /// </summary>
    private static readonly string[] ExpectedOnChangeNames =
    [
        "OnPlotStartDateChange",
        "OnPlotFinishDateChange",
    ];

    /// <summary>
    /// The gate attribute of every command-bearing control and every split container, as
    /// <c>id|attribute</c> with <c>-</c> for no <c>getEnabled</c>. This pins the attribute,
    /// not the resolved value; the truth-table arms stay covered by the state gate tests.
    /// </summary>
    private static readonly string[] ExpectedGateMap =
    [
        "btnInitialiseSheet|GetEnabled",

        "btnAddActivity|GetEnabled",
        "entAsPlannedActivity|-",
        "entAsBuiltActivity|-",
        "entBaselineActivity|-",
        "entCustomActivity|-",
        "entDelayEvent|-",
        "entCriticalInterval|GetCriticalIntervalEnabled",
        "entAsPlannedProcurement|-",
        "entAsBuiltProcurement|-",
        "entBaselineProcurement|-",
        "btnAddMilestone|GetEnabled",
        "entAsPlannedMilestone|-",
        "entAsBuiltMilestone|-",
        "entBaselineMilestone|-",
        "entCriticalMilestone|-",
        "entCustomMilestone|-",
        "btnAddDelineator|GetEnabled",
        "entDelineator|-",
        "entSpacer|-",
        "entSplitter|-",
        "btnPasteActivities|GetEnabled",
        "btnPasteWithPreview|-",
        "btnUndoPaste|GetUndoPasteEnabled",
        "btnColumnVisibilityAll|-",
        "colType|-",
        "colActivityID|-",
        "colDescription|-",
        "colStart|-",
        "colFinish|-",
        "colDuration|-",
        "btnRemove|GetEnabled",

        "btnPromoteToParent|GetEnabled",
        "btnDemoteToChild|GetEnabled",
        "btnMoveUp|GetEnabled",
        "btnMoveDown|GetEnabled",
        "btnExpandAllGroups|GetEnabled",
        "btnCollapseAllGroups|GetEnabled",

        "btnChartTitle|GetEnabled",
        "btnThemeSettings|GetEnabled",
        // R5.28 increment 5 (D2): every style row carries its own enablement projection.
        "sty1|GetCustomStyleRowEnabled", "sty2|GetCustomStyleRowEnabled",
        "sty3|GetCustomStyleRowEnabled", "sty4|GetCustomStyleRowEnabled",
        "sty5|GetCustomStyleRowEnabled", "sty6|GetCustomStyleRowEnabled",
        "sty7|GetCustomStyleRowEnabled", "sty8|GetCustomStyleRowEnabled",
        "sty9|GetCustomStyleRowEnabled", "sty10|GetCustomStyleRowEnabled",
        "sty11|GetCustomStyleRowEnabled", "sty12|GetCustomStyleRowEnabled",
        "sty13|GetCustomStyleRowEnabled", "sty14|GetCustomStyleRowEnabled",
        "sty15|GetCustomStyleRowEnabled", "sty16|GetCustomStyleRowEnabled",
        "sty17|GetCustomStyleRowEnabled", "sty18|GetCustomStyleRowEnabled",
        "sty19|GetCustomStyleRowEnabled", "sty20|GetCustomStyleRowEnabled",
        "ddnDescriptionLabel|GetEnabled",
        "ddnDateLabel|GetEnabled",

        "edtPlotStartDate|GetPlotStartDateEnabled",
        "btnPlotStartCalendar|GetEnabled",
        "chkPlotStartAuto|GetEnabled",
        "edtPlotFinishDate|GetPlotFinishDateEnabled",
        "btnPlotFinishCalendar|GetEnabled",
        "chkPlotFinishAuto|GetEnabled",
        "ddnPlotTimeScale|GetEnabled",
        "A4Portrait|-", "A4Landscape|-", "Presentation16x9|-", "Presentation4x3|-", "SizeCustom|-",
        "btnSizeSetup|GetEnabled",
        "Narrow|GetMarginEnabled", "Normal|GetMarginEnabled",
        "Wide|GetMarginEnabled", "Custom|GetMarginEnabled",
        // R5.28 increment 4 (owner ruling D1): the whole margin split is disabled, so the
        // primary and its container both bind the margin predicate.
        "btnMarginSetup|GetMarginEnabled",
        "btnDurationMode|GetEnabled",
        "btnDurationCalendar|GetEnabled",
        "btnDurationWorking|GetEnabled",
        "btnWorkDaySettings|GetEnabled",

        "btnRefreshSheet|GetEnabled",
        "btnToggleAutoRefresh|GetEnabled",
        "btnWarnings|GetEnabled",
        "btnToggleCellLock|GetEnabled",
        "btnToggleChartLock|GetEnabled",
        "btnDuplicateChart|GetEnabled",
        "btnRepairConfig|GetEnabled",
        "btnValidateSheet|GetEnabled",

        "btnCopyEditable|GetEnabled",
        "btnSendToPowerPoint|GetEnabled",
        "btnExportPng|GetEnabled",
        "btnExportPngTargetClipboard|GetEnabled",
        "btnExportPngTargetFile|GetEnabled",

        "btnDiagnostics|GetEnabled",
        "btnOpenLog|GetEnabled",

        "spbAddActivity|GetEnabled",
        "spbAddMilestone|GetEnabled",
        "spbAddElements|GetEnabled",
        "spbPasteActivities|GetEnabled",
        "spbColumnVisibility|GetEnabled",
        "spbThemeSettings|GetEnabled",
        "spbSize|GetEnabled",
        "spbMargin|GetMarginEnabled",
        "spbDurationMode|GetEnabled",
        "spbRefresh|GetEnabled",
        "spbFix|GetEnabled",
        "spbCopySend|GetEnabled",
        "spbExportPng|GetEnabled",
    ];

    /// <summary>The eight groups the reshaped tab declares.</summary>
    private static readonly string[] ExpectedGroupIds =
    [
        "grpGetStarted",
        "grpData",
        "grpOutline",
        "grpLabels",
        "grpPlotArea",
        "grpSheet",
        "grpExport",
        "grpDiagnostics",
    ];

    /// <summary>The only two parents a <c>box</c> element is allowed to have.</summary>
    private static readonly string[] AllowedBoxParents = ["group", "box"];

    /// <summary>The element names whose <c>id</c> is a command, not a layout container.</summary>
    private static readonly HashSet<string> CommandElements =
    [
        "button",
        "toggleButton",
        "dropDown",
        "editBox",
        "checkBox",
    ];

    [Fact]
    public void Every_command_keeps_its_id()
    {
        string xml = Ribbon.GetCustomUI(WorkbookRibbonId)!;

        Assert.Equal(
            ExpectedCommandIds.Order(StringComparer.Ordinal),
            CommandIds(xml).Order(StringComparer.Ordinal));
        // R5.27 increment 3 (owner ruling 2026-12-08): the 20 style rows, the five size
        // rows and the four margin rows are commands; the three retired drop-downs are not.
        // R5.28 increment 5 (owner ruling D3): btnCustomStylesEdit is removed as a
        // correction of a duplicate row, so the pre-error total is 99, not a reduction.
        // 74 - 3 + 20 + 5 + 4 - 1 = 99.
        Assert.Equal(99, CommandIds(xml).Count);
    }

    [Fact]
    public void The_command_retention_check_names_a_deleted_control()
    {
        // Positive control: deleting one button must surface that id as missing.
        string xml = Ribbon.GetCustomUI(WorkbookRibbonId)!;
        HashSet<string> actual = CommandIds(Mutate(xml, RibbonControlIds.Remove, rename: null));

        Assert.Equal(
            [RibbonControlIds.Remove],
            ExpectedCommandIds.Except(actual, StringComparer.Ordinal));
    }

    [Fact]
    public void The_command_retention_check_names_both_sides_of_a_rename()
    {
        // Positive control: a renamed id must be reported as both missing and extra, so a
        // silent rename cannot pass as a set-preserving move.
        const string RenamedId = "btnOpenLogRenamed";
        string xml = Ribbon.GetCustomUI(WorkbookRibbonId)!;
        HashSet<string> actual = CommandIds(Mutate(xml, RibbonControlIds.OpenLog, RenamedId));

        Assert.Equal(
            [RibbonControlIds.OpenLog],
            ExpectedCommandIds.Except(actual, StringComparer.Ordinal));
        Assert.Equal(
            [RenamedId],
            actual.Except(ExpectedCommandIds, StringComparer.Ordinal));
    }

    [Fact]
    public void Every_callback_name_is_retained_and_resolves()
    {
        string xml = Ribbon.GetCustomUI(WorkbookRibbonId)!;
        XDocument doc = XDocument.Parse(xml);

        Assert.Equal(
            ExpectedOnActionNames.Order(StringComparer.Ordinal),
            doc.Descendants()
                .Select(element => (string?)element.Attribute("onAction"))
                .Where(value => value is not null)
                .Select(value => value!)
                .Distinct(StringComparer.Ordinal)
                .Order(StringComparer.Ordinal));

        Assert.Equal(
            ExpectedOnChangeNames.Order(StringComparer.Ordinal),
            doc.Descendants()
                .Select(element => (string?)element.Attribute("onChange"))
                .Where(value => value is not null)
                .Select(value => value!)
                .Distinct(StringComparer.Ordinal)
                .Order(StringComparer.Ordinal));

        // onChange belongs to the edit boxes only. A drop-down commit is onAction in
        // RibbonX, so an onChange elsewhere would be a callback Excel never raises.
        Assert.All(
            doc.Descendants().Where(element => element.Attribute("onChange") is not null),
            element => Assert.Equal("editBox", element.Name.LocalName));

        Assert.Empty(ValidateCallbacks(xml, typeof(GanttRibbon)));
    }

    [Fact]
    public void Every_id_bearing_element_still_hangs_off_the_tab()
    {
        // The reshape can move a control into any container it likes, but never out of the
        // tab: an orphaned element would be invisible in Excel and still pass an id check.
        XDocument doc = XDocument.Parse(Ribbon.GetCustomUI(WorkbookRibbonId)!);

        List<string> orphans =
        [
            .. doc.Descendants()
                .Where(element => element.Attribute("id") is not null)
                .Where(element => element.AncestorsAndSelf()
                    .All(ancestor => (string?)ancestor.Attribute("id") != RibbonControlIds.Tab))
                .Select(element => (string?)element.Attribute("id") ?? "(missing id)"),
        ];

        Assert.Empty(orphans);
    }

    [Fact]
    public void Every_control_and_split_container_keeps_its_gate_attribute()
    {
        string xml = Ribbon.GetCustomUI(WorkbookRibbonId)!;

        Assert.Equal(
            ExpectedGateMap.Order(StringComparer.Ordinal),
            GateMap(xml).Order(StringComparer.Ordinal));
        // The baseline is stated as a count as well as a set: 99 commands + 13 splits.
        // R5.28 increment 5 (D3) removed btnCustomStylesEdit, so the pre-error 112 is
        // restored; the style rows now declare GetCustomStyleRowEnabled.
        Assert.Equal(112, GateMap(xml).Count);
    }

    [Fact]
    public void The_gate_map_check_names_a_dropped_gate()
    {
        // Positive control: dropping getEnabled from one button must fail and name it.
        string xml = Ribbon.GetCustomUI(WorkbookRibbonId)!;
        string mutated = DropGate(xml, RibbonControlIds.RefreshSheet);

        Assert.Contains(
            $"{RibbonControlIds.RefreshSheet}|-",
            GateMap(mutated),
            StringComparer.Ordinal);
    }

    [Fact]
    public void The_tab_declares_the_eight_reshaped_groups()
    {
        XDocument doc = XDocument.Parse(Ribbon.GetCustomUI(WorkbookRibbonId)!);
        XNamespace ns = doc.Root!.Name.Namespace;

        Assert.Equal(
            ExpectedGroupIds.Order(StringComparer.Ordinal),
            doc.Descendants(ns + "group")
                .Select(element => (string?)element.Attribute("id"))
                .Where(id => id is not null)
                .Select(id => id!)
                .Order(StringComparer.Ordinal));

        // The three retired group ids must stay retired. They are gone from
        // RibbonControlIds as well, so a stale reference is a compile error.
        Assert.DoesNotContain(
            doc.Descendants(ns + "group"),
            element => (string?)element.Attribute("id") is "grpColumns" or "grpStyleTheme" or "grpPlotSize");
    }

    /// <summary>
    /// R5.27 increment 3 (owner instruction 2026-12-08): the increment-2 date splits are
    /// reverted, so each date row is the four sibling controls again — Label, edit box,
    /// icon-only picker, Auto box — and nothing inside <c>boxChartDates</c> is a
    /// <c>splitButton</c>.
    /// </summary>
    /// <remarks>
    /// Successor to `The_date_rows_keep_the_picker_direct_and_put_auto_in_its_menu`.
    /// It is stronger, not merely different: the old fact pinned the split shape and its
    /// menu row, while this one pins the sibling order AND the absence of any split in the
    /// date column, so a re-split fails here even if it arrives with a different id.
    /// </remarks>
    [Fact]
    public void The_date_rows_keep_the_picker_as_a_sibling_and_carry_no_split()
    {
        XDocument doc = XDocument.Parse(Ribbon.GetCustomUI(WorkbookRibbonId)!);
        XNamespace ns = doc.Root!.Name.Namespace;

        XElement dates = Assert.Single(
            doc.Descendants(ns + "box"),
            element => (string?)element.Attribute("id") == "boxChartDates");

        Assert.Empty(dates.Descendants(ns + "splitButton"));

        foreach ((string boxId, string labelId, string labelText, string editId,
                  string pickerId, string autoId, string editKeytip, string pickerKeytip,
                  string autoKeytip, string pickerAction, string autoGetter) in new[]
                 {
                     ("boxPlotStart", "lblPlotStartDate", "Start", "edtPlotStartDate",
                      "btnPlotStartCalendar", "chkPlotStartAuto", "SD", "SC", "SA",
                      "OnPlotStartCalendarClick", "GetPlotStartAuto"),
                     ("boxPlotFinish", "lblPlotFinishDate", "Finish", "edtPlotFinishDate",
                      "btnPlotFinishCalendar", "chkPlotFinishAuto", "FD", "FC", "FA",
                      "OnPlotFinishCalendarClick", "GetPlotFinishAuto"),
                 })
        {
            XElement row = Assert.Single(dates.Elements(ns + "box"),
                element => (string?)element.Attribute("id") == boxId);

            Assert.Equal(
                [labelId, editId, pickerId, autoId],
                row.Elements().Select(element => (string?)element.Attribute("id")));

            XElement label = Assert.Single(row.Elements(ns + "labelControl"));
            Assert.Equal(labelText, (string?)label.Attribute("label"));

            XElement edit = Assert.Single(row.Elements(ns + "editBox"));
            Assert.Equal(editKeytip, (string?)edit.Attribute("keytip"));

            XElement picker = Assert.Single(row.Elements(ns + "button"));
            Assert.Equal(pickerId, (string?)picker.Attribute("id"));
            Assert.Equal("false", (string?)picker.Attribute("showLabel"));
            Assert.Equal(pickerKeytip, (string?)picker.Attribute("keytip"));
            Assert.Equal("GetEnabled", (string?)picker.Attribute("getEnabled"));
            Assert.Equal(pickerAction, (string?)picker.Attribute("onAction"));

            XElement auto = Assert.Single(row.Elements(ns + "checkBox"));
            Assert.Equal(autoId, (string?)auto.Attribute("id"));
            Assert.Equal(autoKeytip, (string?)auto.Attribute("keytip"));
            Assert.Equal(autoGetter, (string?)auto.Attribute("getPressed"));
            Assert.Equal("GetEnabled", (string?)auto.Attribute("getEnabled"));
        }
    }

    /// <summary>
    /// R5.27 increment 3 (owner ruling 2026-12-08), revised by R5.28 increment 5 (rulings
    /// D2/D3): the theme split's menu is one contiguous bank of exactly
    /// <see cref="RibbonControlIds.CustomStyleRowCount"/> style rows and nothing else. Each
    /// row projects its label, visibility and enablement; a missed or duplicated row, a
    /// separator, the removed dialog row, or a missing gate fails here. R5.29 increment A
    /// makes every row a <c>toggleButton</c> whose <c>getPressed</c> marks the active style.
    /// </summary>
    [Fact]
    public void The_theme_menu_pins_the_twenty_row_style_bank()
    {
        XDocument doc = XDocument.Parse(Ribbon.GetCustomUI(WorkbookRibbonId)!);
        XNamespace ns = doc.Root!.Name.Namespace;

        XElement menu = Assert.Single(
            doc.Descendants(ns + "menu"),
            element => (string?)element.Attribute("id") == RibbonControlIds.ThemeSettingsMenu);

        string[] rowIds =
        [
            .. menu.Elements(ns + "toggleButton")
                .Select(element => (string?)element.Attribute("id"))
                .Where(id => id is not null
                    && id.StartsWith(RibbonControlIds.CustomStyleRowPrefix, StringComparison.Ordinal))
                .Select(id => id!),
        ];

        Assert.Equal(RibbonControlIds.CustomStyleRowCount, rowIds.Length);
        Assert.Equal(RibbonControlIds.CustomStyleRowIds(), rowIds);
        Assert.Equal(
            RibbonControlIds.CustomStyleRowIds(),
            menu.Elements().Select(element => (string?)element.Attribute("id")));

        foreach (XElement row in menu.Elements(ns + "toggleButton"))
        {
            Assert.Equal("GetCustomStyleRowLabel", (string?)row.Attribute("getLabel"));
            Assert.Equal("GetCustomStyleRowVisible", (string?)row.Attribute("getVisible"));
            Assert.Equal("GetCustomStyleRowEnabled", (string?)row.Attribute("getEnabled"));
            Assert.Equal("GetCustomStyleRowPressed", (string?)row.Attribute("getPressed"));
            Assert.Equal("OnCustomStyleRowPick", (string?)row.Attribute("onAction"));
        }
    }

    [Fact]
    public void Every_split_button_is_one_primary_plus_one_non_empty_menu()
    {
        // R5.27 increment 3: the increment-2 date splits are reverted, so the count falls
        // 12 -> 10. It is pinned beside the shape check so a new split must be added to
        // this number and to the gate map deliberately.
        XDocument doc = XDocument.Parse(Ribbon.GetCustomUI(WorkbookRibbonId)!);
        XNamespace ns = doc.Root!.Name.Namespace;

        List<XElement> splits = [.. doc.Descendants(ns + "splitButton")];
        // R5.27 increment 3: the date revert removed two (12 -> 10), the Format theme
        // split adds one (10 -> 11), and the Size and Margin splits add two (11 -> 13).
        Assert.Equal(13, splits.Count);

        foreach (XElement split in splits)
        {
            string id = (string?)split.Attribute("id") ?? "(missing id)";
            XElement primary = Assert.Single(
                split.Elements(),
                child => child.Name.LocalName is "button" or "toggleButton");
            Assert.Equal("button", primary.Name.LocalName);
            XElement menu = Assert.Single(split.Elements(ns + "menu"));
            Assert.NotEmpty(menu.Elements());
            Assert.False(string.IsNullOrEmpty(id), "A split button declares no id.");
            Assert.Equal("large", (string?)split.Attribute("size"));
        }
    }

    [Fact]
    public void No_dropdown_editbox_or_combobox_sits_inside_a_menu()
    {
        // RibbonX forbids these as menu children. The reshape relies on that constraint
        // when it decides what may move into a split's menu, so it is pinned.
        XDocument doc = XDocument.Parse(Ribbon.GetCustomUI(WorkbookRibbonId)!);
        XNamespace ns = doc.Root!.Name.Namespace;

        Assert.Empty(
            doc.Descendants()
                .Where(element => element.Name.LocalName is "dropDown" or "editBox" or "comboBox")
                .Where(element => element.Ancestors(ns + "menu").Any())
                .Select(element => (string?)element.Attribute("id") ?? "(missing id)"));
    }

    [Fact]
    public void Every_box_is_a_group_child_or_a_box_child()
    {
        // The Format and Chart merges use a vertical box inside a group with horizontal
        // rows inside it. Microsoft's CT_Box permits box-in-box; this pin states the only
        // two parents the document is allowed to use, so a future edit cannot invent a
        // third one (for example a box inside a menu) without failing here.
        XDocument doc = XDocument.Parse(Ribbon.GetCustomUI(WorkbookRibbonId)!);

        Assert.All(
            doc.Descendants().Where(element => element.Name.LocalName == "box"),
            element => Assert.Contains(element.Parent!.Name.LocalName, AllowedBoxParents));
    }

    /// <summary>The command-bearing ids in a RibbonX document.</summary>
    private static HashSet<string> CommandIds(string xml)
    {
        XDocument doc = XDocument.Parse(xml);
        return
        [
            .. doc.Descendants()
                .Where(element => CommandElements.Contains(element.Name.LocalName))
                .Select(element => (string?)element.Attribute("id"))
                .Where(id => id is not null)
                .Select(id => id!),
        ];
    }

    /// <summary>The <c>id|gate</c> map for commands and split containers.</summary>
    private static List<string> GateMap(string xml)
    {
        XDocument doc = XDocument.Parse(xml);
        return
        [
            .. doc.Descendants()
                .Where(element => CommandElements.Contains(element.Name.LocalName)
                    || element.Name.LocalName == "splitButton")
                .Select(element =>
                {
                    string id = (string?)element.Attribute("id") ?? "(missing id)";
                    string gate = (string?)element.Attribute("getEnabled") ?? "-";
                    return $"{id}|{gate}";
                }),
        ];
    }

    /// <summary>
    /// Removes one id-bearing element, or renames it when <paramref name="rename"/> is set.
    /// </summary>
    private static string Mutate(string xml, string id, string? rename)
    {
        XDocument doc = XDocument.Parse(xml);
        XElement element = doc.Descendants()
            .Single(candidate => (string?)candidate.Attribute("id") == id);

        if (rename is null)
        {
            element.Remove();
        }
        else
        {
            element.SetAttributeValue("id", rename);
        }

        return doc.ToString(SaveOptions.DisableFormatting);
    }

    /// <summary>Removes the <c>getEnabled</c> attribute from one control.</summary>
    private static string DropGate(string xml, string id)
    {
        XDocument doc = XDocument.Parse(xml);
        doc.Descendants()
            .Single(candidate => (string?)candidate.Attribute("id") == id)
            .Attribute("getEnabled")!
            .Remove();
        return doc.ToString(SaveOptions.DisableFormatting);
    }
}
