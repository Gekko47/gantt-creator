using System.Reflection;
using System.Runtime.InteropServices;
using System.Xml.Linq;
using ExcelDna.Integration.CustomUI;
using GanttCreator.Core;
using static GanttCreator.AddIn.Tests.RibbonTestSupport;

// CA2000: test fixtures are deliberately not disposed — the code under test
// (GanttRibbon) does not own disposable resources, and these are plain strings
// / reflection results. Scoped to this file.
#pragma warning disable CA2000

namespace GanttCreator.AddIn.Tests;

/// <summary>
/// The RibbonX surface contract for <see cref="GanttRibbon"/>, read from the XML
/// <see cref="GanttRibbon.GetCustomUI"/> returns: the tab and group shape, every callback that must
/// resolve, the gated and labelled controls, the glyph map, the entity menus and the export group.
/// </summary>
/// <remarks>
/// These facts pin the document rather than a click. None of them require Excel, and none of them
/// drive a product callback, so a failure here names the ribbon markup or its callback contract
/// rather than a command.
/// </remarks>
[Collection("diagnostics-service")]
public sealed partial class GanttRibbonXmlTests
{
    [Fact]
    public void GanttRibbon_is_public_ComVisible_ExcelRibbon_derived_and_has_parameterless_ctor()
    {
        Type type = typeof(GanttRibbon);

        Assert.True(type.IsPublic, "Excel-DNA requires a public ribbon type.");
        ComVisibleAttribute? ComVisibleAttribute =
            type.GetCustomAttribute<ComVisibleAttribute>(inherit: true);
        Assert.True(
            ComVisibleAttribute is not null && ComVisibleAttribute.Value == true,
            "The ribbon type must be [ComVisible(true)] for COM registration.");
        Assert.True(
            typeof(ExcelRibbon).IsAssignableFrom(type),
            "Excel-DNA only auto-registers ExcelRibbon descendants (IsRibbonType).");
        System.Reflection.ConstructorInfo? ctor = type.GetConstructor(Type.EmptyTypes);
        Assert.NotNull(ctor);
        Assert.True(
            ctor!.IsPublic,
            "Excel-DNA instantiates the ribbon via Activator.CreateInstance, which requires a public parameterless constructor.");
    }

    [Fact]
    public void GetCustomUI_returns_the_ribbon_xml_for_the_workbook_id()
    {
        string? xml = Ribbon.GetCustomUI(WorkbookRibbonId);

        Assert.NotNull(xml);
        Assert.NotEmpty(xml);
        Assert.Contains("customUI", xml, StringComparison.Ordinal);
    }
    [Fact]
    public void Every_ribbon_group_declares_the_visible_callback()
    {
        Assert.Empty(GroupsMissingVisibleCallback(Ribbon.GetCustomUI(WorkbookRibbonId)!));
    }

    [Fact]
    public void The_visible_callback_validator_flags_a_group_that_omits_it()
    {
        // Positive test: a group without getVisible must be named, not silently
        // accepted. Without this, the check above would pass by matching nothing.
        const string xml = """
            <customUI xmlns="http://schemas.microsoft.com/office/2009/07/customui">
              <ribbon><tabs><tab id="tab">
                <group id="grpGood" getVisible="GetVisible"/>
                <group id="grpBad"/>
              </tab></tabs></ribbon>
            </customUI>
            """;

        Assert.Equal(["grpBad"], GroupsMissingVisibleCallback(xml));
    }

    [Fact]
    public void Get_started_holds_exactly_the_large_initialise_button()
    {
        XDocument doc = XDocument.Parse(Ribbon.GetCustomUI(WorkbookRibbonId)!);
        XNamespace ns = doc.Root!.Name.Namespace;
        XElement group = Assert.Single(
            doc.Descendants(ns + "group"),
            element => (string?)element.Attribute("id") == RibbonControlIds.GetStartedGroup);

        XElement button = Assert.Single(group.Elements());
        Assert.Equal(RibbonControlIds.InitialiseSheet, (string?)button.Attribute("id"));
        Assert.Equal("large", (string?)button.Attribute("size"));
    }

    [Fact]
    public void The_custom_style_selector_lives_in_the_style_group()
    {
        // Owner ruling 2026-11-17: a row's style is a Style subject, not a Labels one.
        // Owner request 2026-12-02: Theme settings, the caption and the selector share one
        // vertical box, so the button heads the stack and the selector sits below its
        // caption. Chart title moved to the Labels group. Pinned so a later layout pass
        // cannot move either control back without this fact following.
        XDocument doc = XDocument.Parse(Ribbon.GetCustomUI(WorkbookRibbonId)!);
        XNamespace ns = doc.Root!.Name.Namespace;

        XElement style = Assert.Single(
            doc.Descendants(ns + "group"),
            element => (string?)element.Attribute("id") == RibbonControlIds.StyleThemeGroup);
        XElement labels = Assert.Single(
            doc.Descendants(ns + "group"),
            element => (string?)element.Attribute("id") == RibbonControlIds.LabelsGroup);

        XElement customStyle = Assert.Single(style.Elements());
        Assert.Equal("boxCustomStyle", (string?)customStyle.Attribute("id"));
        Assert.Equal("vertical", (string?)customStyle.Attribute("boxStyle"));

        string?[] boxChildren =
            [.. customStyle.Elements().Select(element => (string?)element.Attribute("id"))];
        Assert.Equal(
            new string?[]
            {
                RibbonControlIds.ThemeSettings,
                "lblCustomStyle",
                RibbonControlIds.CustomStyle,
            },
            boxChildren);

        Assert.Single(
            style.Descendants(ns + "dropDown"),
            element => (string?)element.Attribute("id") == RibbonControlIds.CustomStyle);
        XElement caption = Assert.Single(
            style.Descendants(ns + "labelControl"),
            element => (string?)element.Attribute("id") == "lblCustomStyle");
        Assert.Equal("Custom style:", (string?)caption.Attribute("label"));

        // The chart title now heads the Labels group and is no longer in Style.
        Assert.Contains(
            labels.Elements(ns + "button"),
            element => (string?)element.Attribute("id") == RibbonControlIds.ChartTitle);
        Assert.DoesNotContain(
            style.Descendants(ns + "button"),
            element => (string?)element.Attribute("id") == RibbonControlIds.ChartTitle);

        Assert.DoesNotContain(
            labels.Descendants(ns + "dropDown"),
            element => (string?)element.Attribute("id") == RibbonControlIds.CustomStyle);
    }

    [Fact]
    public void The_sheet_group_puts_the_fix_and_refresh_splits_beside_one_stacked_column()
    {
        // R5.18e (owner ruling 2026-11-13): Refresh is the group's primary action, so it
        // is large and the secondary controls stack beside it in one vertical box, in the
        // owner's order: warnings, cells, chart.
        // R5.20 (owner ruling 2026-11-16): the primary is a splitButton so the automatic
        // refresh switch lives in its menu, and `size="large"` belongs on the splitButton.
        // Owner request 2026-12-02: the Fix split moved here from Data and sits after the stack.
        XDocument doc = XDocument.Parse(Ribbon.GetCustomUI(WorkbookRibbonId)!);
        XNamespace ns = doc.Root!.Name.Namespace;
        XElement group = Assert.Single(
            doc.Descendants(ns + "group"),
            element => (string?)element.Attribute("id") == RibbonControlIds.SheetGroup);

        XElement[] children = [.. group.Elements()];
        Assert.Equal(3, children.Length);

        XElement split = children[0];
        Assert.Equal("splitButton", split.Name.LocalName);
        Assert.Equal(RibbonControlIds.RefreshSplit, (string?)split.Attribute("id"));
        Assert.Equal("large", (string?)split.Attribute("size"));

        XElement refresh = Assert.Single(split.Elements(ns + "button"));
        Assert.Equal(RibbonControlIds.RefreshSheet, (string?)refresh.Attribute("id"));
        Assert.Null(refresh.Attribute("size"));

        XElement menu = Assert.Single(split.Elements(ns + "menu"));
        Assert.Equal(RibbonControlIds.RefreshMenu, (string?)menu.Attribute("id"));
        XElement toggle = Assert.Single(menu.Elements(ns + "toggleButton"));
        Assert.Equal(RibbonControlIds.ToggleAutoRefresh, (string?)toggle.Attribute("id"));

        XElement stack = children[1];
        Assert.Equal("box", stack.Name.LocalName);
        Assert.Equal("vertical", (string?)stack.Attribute("boxStyle"));
        string?[] stacked = [.. stack.Elements().Select(element => (string?)element.Attribute("id"))];
        Assert.Equal(
            new string?[]
            {
                RibbonControlIds.Warnings,
                RibbonControlIds.ToggleCellLock,
                RibbonControlIds.ToggleChartLock,
                // R11.3e: Duplicate chart is the stack's fourth row, below the two toggles.
                RibbonControlIds.DuplicateChart,
            },
            stacked);

        // Owner edit 2026-12-02: the Fix split is the group's last child, after the stack.
        XElement fix = children[2];
        Assert.Equal("splitButton", fix.Name.LocalName);
        Assert.Equal(RibbonControlIds.FixSplit, (string?)fix.Attribute("id"));
        Assert.Equal("large", (string?)fix.Attribute("size"));
        XElement repair = Assert.Single(fix.Elements(ns + "button"));
        Assert.Equal(RibbonControlIds.RepairConfig, (string?)repair.Attribute("id"));
        Assert.Null(repair.Attribute("size"));
        XElement fixMenu = Assert.Single(fix.Elements(ns + "menu"));
        Assert.Equal(RibbonControlIds.FixMenu, (string?)fixMenu.Attribute("id"));
        XElement validate = Assert.Single(fixMenu.Elements(ns + "button"));
        Assert.Equal(RibbonControlIds.ValidateSheet, (string?)validate.Attribute("id"));
    }

    [Fact]
    public void Both_lock_toggles_state_their_current_state_through_getLabel()
    {
        // R5.18f (owner ruling 2026-11-13): the label describes the state the toggle is in, because
        // the pressed state already says what is true. The icon is deliberately unchanged: no
        // open-padlock imageMso exists in the gallery and the idMso table, so an action-shaped
        // label would contradict the glyph as well as the toggle.
        XDocument doc = XDocument.Parse(Ribbon.GetCustomUI(WorkbookRibbonId)!);
        XNamespace ns = doc.Root!.Name.Namespace;

        foreach ((string id, string callback) in new[]
        {
            (RibbonControlIds.ToggleCellLock, nameof(GanttRibbon.GetToggleCellLockLabel)),
            (RibbonControlIds.ToggleChartLock, nameof(GanttRibbon.GetToggleChartLockLabel)),
            // R5.20: the automatic-refresh toggle follows the same rule. Its state is a
            // persisted setting rather than a protection flag, and the wording is owned by
            // RibbonStateService.AutoRefreshLabel so the three toggles read alike.
            (RibbonControlIds.ToggleAutoRefresh, nameof(GanttRibbon.GetToggleAutoRefreshLabel)),
        })
        {
            XElement toggle = Assert.Single(
                doc.Descendants(ns + "toggleButton"),
                element => (string?)element.Attribute("id") == id);
            Assert.Null(toggle.Attribute("label"));
            Assert.Equal(callback, (string?)toggle.Attribute("getLabel"));
        }
    }

    [Theory]
    [InlineData(true, "Chart locked")]
    [InlineData(false, "Chart unlocked")]
    public void The_chart_lock_label_states_the_current_state(bool locked, string expected) =>
        Assert.Equal(expected, RibbonStateService.ChartLockLabel(locked));

    [Theory]
    [InlineData(true, "Cells locked")]
    [InlineData(false, "Cells unlocked")]
    public void The_cell_lock_label_states_the_current_state(bool locked, string expected) =>
        Assert.Equal(expected, RibbonStateService.CellLockLabel(locked));

    [Fact]
    public void Ribbon_xml_parses_and_uses_the_office_2009_namespace()
    {
        string xml = Ribbon.GetCustomUI(WorkbookRibbonId)!;

        XDocument doc = XDocument.Parse(xml);
        XElement? root = doc.Root;
        Assert.NotNull(root);
        Assert.Equal("customUI", root.Name.LocalName, ignoreCase: false);

        // The 2009/07 namespace targets Excel 2010+, the supported baseline.
        string ns = root.Name.NamespaceName;
        Assert.Equal(NamespaceCustomUI2010, ns);
    }

    [Fact]
    public void Ribbon_declares_exactly_one_gantt_creator_tab_with_expected_id_and_label()
    {
        string xml = Ribbon.GetCustomUI(WorkbookRibbonId)!;
        XDocument doc = XDocument.Parse(xml);

        // Elements live in the CustomUI 2009/07 default namespace, so queries
        // must be namespace-qualified to match.
        XNamespace ns = NamespaceCustomUI2010;
        List<XElement> tabs = doc.Descendants(ns + "tab").ToList();
        Assert.Single(tabs);

        XElement tab = tabs[0];
        Assert.Equal(
            "tabGanttCreator",
            tab.Attribute("id")?.Value,
            ignoreCase: false);
        Assert.Equal(
            "Gantt Creator",
            tab.Attribute("label")?.Value,
            ignoreCase: false);
    }

    [Fact]
    public void Callback_contract_all_callbacks_in_the_real_xml_resolve_to_public_methods()
    {
        string xml = Ribbon.GetCustomUI(WorkbookRibbonId)!;

        List<string> unresolved = ValidateCallbacks(xml, typeof(GanttRibbon));

        Assert.Empty(unresolved);
    }

    [Fact]
    public void Callback_contract_reports_a_missing_callback_method_positive_test()
    {
        // A deliberately broken document whose onAction references a method that
        // does not exist on the ribbon type. Proves the validator actually
        // catches violations rather than vacuously passing.
        const string brokenXml = @"<?xml version='1.0' encoding='utf-8'?>
<customUI xmlns='http://schemas.microsoft.com/office/2009/07/customui'>
  <ribbon>
    <tabs>
      <tab id='tabGanttCreator' label='Gantt Creator'>
        <group id='grpPlaceholder' label='Gantt Creator'>
          <button id='btnBroken' label='Broken' onAction='DoesNotExist'/>
        </group>
      </tab>
    </tabs>
  </ribbon>
</customUI>";

        List<string> unresolved = ValidateCallbacks(brokenXml, typeof(GanttRibbon));

        Assert.Contains("DoesNotExist", unresolved);
    }

    /// <summary>
    /// Every toggleButton onAction resolves to a method that declares the pressed argument.
    /// </summary>
    /// <remarks>
    /// <para>
    /// Live Excel reported "Callback signature mismatch: OnToggleCellLockClick" the first time the
    /// 2026-11-09 toggle buttons were pressed. RibbonX gives a <c>toggleButton</c> a different
    /// <c>onAction</c> signature from a <c>button</c>: <c>void (IRibbonControl, bool isPressed)</c>
    /// versus <c>void (IRibbonControl)</c>. <see cref="ValidateCallbacks"/> only resolves NAMES, so the
    /// name-only contract above passed while every click failed.
    /// </para>
    /// <para>
    /// This is the pin for that class of defect: the element type decides the arity, so the assertion
    /// is made per element type rather than per callback name. The positive control below keeps the
    /// loop from passing vacuously if the toggles are ever removed.
    /// </para>
    /// </remarks>
    [Fact]
    public void Toggle_button_callbacks_declare_the_pressed_argument()
    {
        string xml = Ribbon.GetCustomUI(WorkbookRibbonId)!;
        XDocument doc = XDocument.Parse(xml);
        XNamespace ns = NamespaceCustomUI2010;

        List<XElement> toggles = [.. doc.Descendants(ns + "toggleButton")];
        Assert.NotEmpty(toggles);

        List<string> mismatched = [];
        foreach (XElement toggle in toggles)
        {
            string? callback = toggle.Attribute("onAction")?.Value;
            if (string.IsNullOrEmpty(callback))
            {
                continue;
            }

            System.Reflection.MethodInfo? method = typeof(GanttRibbon).GetMethod(callback);
            System.Reflection.ParameterInfo[] parameters =
                method?.GetParameters() ?? [];

            bool declaresPressed = parameters.Length == 2
                && parameters[0].ParameterType == typeof(IRibbonControl)
                && parameters[1].ParameterType == typeof(bool);
            if (!declaresPressed)
            {
                mismatched.Add(callback);
            }
        }

        Assert.Empty(mismatched);
    }

    [Fact]
    public void Ribbon_declares_getEnabled_on_exactly_the_gated_controls()
    {
        // R2.2 adds the Initialise sheet button to the Data group and R2.6 adds
        // Validate beside it; both are gated on the same workbook fact as
        // Diagnostics. The set is pinned here so adding or dropping a gated
        // control fails the contract instead of silently changing the surface.
        // R5.1 adds the plot start/finish date boxes (gated on workbook +
        // initialised + not AUTO) and R5.2 adds the grpPlotTimeScale and
        // grpPlotSize groups: the scale dropdown, the month label-form
        // dropdown beside it, the margin combobox and its companion
        // centimetre box, and the four preset buttons are all gated on
        // workbook + initialised, so they join the pinned set. The two
        // read-only width/height displays are permanently disabled through
        // the dedicated GetPlotDimensionsEnabled getter (work item R5.2 D4),
        // so they carry NO getEnabled on the shared truth table and are
        // pinned separately below. The query groups by element type (buttons,
        // then dropdowns, then edit boxes), each in document order.
        string xml = Ribbon.GetCustomUI(WorkbookRibbonId)!;
        XDocument doc = XDocument.Parse(xml);
        XNamespace ns = NamespaceCustomUI2010;

        // toggleButton is queried too: the 2026-11-09 CHART and CELL lock toggles are toggle buttons
        // and declare getEnabled on the same workbook+initialised truth table. Leaving them out of the
        // query would let a gated toggle be added or dropped without this pin noticing. They therefore
        // appear in the pinned list after every <button>, which is why they are listed there rather
        // than beside the buttons they sit next to in the XML.
        // R5.18h's column control became a `menu` (owner ruling 2026-11-14), so menus
        // join the query between dropdowns and edit boxes; a gated menu dropped or added
        // without this pin noticing is exactly what the pin exists to stop.
        // R2.11f gives Undo paste its own dedicated getter: its availability is session
        // state, not a RibbonState fact. It is excluded here like the read-only plot
        // dimensions and pinned separately below, so the shared truth table keeps meaning
        // exactly the controls RibbonState.IsEnabled answers.
        var gatedIds = doc.Descendants(ns + "button")
            .Concat(doc.Descendants(ns + "toggleButton"))
            .Concat(doc.Descendants(ns + "dropDown"))
            .Concat(doc.Descendants(ns + "menu"))
            .Concat(doc.Descendants(ns + "editBox"))
            .Where(button => button.Attribute("getEnabled") is not null
                && button.Attribute("getEnabled")?.Value
                    is not ("GetPlotDimensionsEnabled" or "GetUndoPasteEnabled"))
            .Select(button => button.Attribute("id")?.Value)
            .ToList();

        Assert.Equal(
            [
                RibbonControlIds.InitialiseSheet,
                // Owner request 2026-12-02: the Fix split moved to the Sheet group, so
                // Add activity leads the Data group.
                RibbonControlIds.AddActivity,
                // R5.16: the Critical Interval item is the only entity menu item
                // with its own gate, so it appears next in document order.
                RibbonControlIds.CriticalIntervalMenuItem,
                RibbonControlIds.AddMilestone,
                RibbonControlIds.AddDelineator,
                RibbonControlIds.PasteActivities,
                RibbonControlIds.Remove,
                // R5.16a: the merged Outline group. Promote/Demote then Up/Down
                // then Expand/Collapse, in document order.
                RibbonControlIds.PromoteToParent,
                RibbonControlIds.DemoteToChild,
                RibbonControlIds.MoveUp,
                RibbonControlIds.MoveDown,
                RibbonControlIds.ExpandAllGroups,
                RibbonControlIds.CollapseAllGroups,
                // Owner request 2026-12-02: Chart title heads the Labels group, which
                // precedes Style, so it comes before Theme settings.
                RibbonControlIds.ChartTitle,
                RibbonControlIds.ThemeSettings,
                // R5.1a: each calendar button carries its edit box's exact gate,
                // so an enabled picker can never sit beside a disabled box.
                RibbonControlIds.PlotStartCalendar,
                RibbonControlIds.PlotFinishCalendar,
                // R5.25: the duration split's primary and its Work day settings row sit
                // in the Chart group after the two calendar pickers.
                RibbonControlIds.DurationModePrimary,
                RibbonControlIds.WorkdaySettings,
                // Owner request 2026-12-02: the Sheet group order is Refresh, then the
                // stack, then the Fix split the owner placed last.
                RibbonControlIds.RefreshSheet,
                RibbonControlIds.Warnings,
                // R11.3e: Duplicate chart is a button in the Sheet group's stack, gated on the
                // same Ready + active-Gantt-sheet fact as the Export group's chart commands,
                // so the query names it here between Warnings and Copy Editable.
                RibbonControlIds.DuplicateChart,
                RibbonControlIds.RepairConfig,
                RibbonControlIds.ValidateSheet,
                // R6.8: Copy Editable sits in the new Export group, between the Sheet and
                // Diagnostics groups in document order, and carries the same R5.16b gate.
                RibbonControlIds.CopyEditable,
                // R7.6: Send to PowerPoint follows Copy Editable in the Export group's
                // document order and shares its corrected Mode == Ready gate.
                RibbonControlIds.SendToPowerPoint,
                // R8.8: Export PNG is the Export group's split button's main action, gated on
                // the same Ready + active-Gantt-sheet fact as Copy Editable; the command
                // ensures chart freshness itself.
                RibbonControlIds.ExportPng,
                RibbonControlIds.Diagnostics,
                RibbonControlIds.OpenLog,
                // R5.25: the two mutually exclusive duration mode toggles sit in the Chart
                // group's menu, so they precede the Sheet group's auto-refresh toggle in
                // document order.
                RibbonControlIds.DurationModeCalendar,
                RibbonControlIds.DurationModeWorking,
                // Owner ruling 2026-11-09: the CHART and CELL lock toggles replace the shape pair.
                // They are gated on workbook + initialised alone — a toggle must always be reachable,
                // because its state is what the user came to change. R5.18e stacks them with the
                // Warnings button in the Sheet group's vertical box, cells before chart, so the
                // document order follows the owner's requested stack.
                // R5.20 adds the automatic-refresh toggle inside the Refresh split button's menu.
                // It is a toggleButton like the lock pair, so the query picks it up, and it is
                // gated on the same facts for the same reason: an off switch must stay pressable
                // or the user could never turn it back on. It appears first because the Sheet
                // group precedes the Diagnostics group in document order.
                RibbonControlIds.ToggleAutoRefresh,
                RibbonControlIds.ToggleCellLock,
                RibbonControlIds.ToggleChartLock,
                // R8.8: the two PNG-export target toggles live in the Export PNG split
                // button's menu, after the Sheet group in document order. They share the
                // split's Ready + active-Gantt-sheet gate (owner decision 2026-12-02).
                RibbonControlIds.ExportPngTargetClipboard,
                RibbonControlIds.ExportPngTargetFile,
                // R5.5: the description-label dropdown is the first
                // selection-gated control — it shares the workbook+initialised
                // part of the truth table and adds the single-row condition
                // inside it. R5.14 adds the parallel date-label dropdown
                // beside it in the Labels group, gated on the same facts.
                // R5.6a adds the custom-style dropdown after it (document
                // order), gated on a single style-key row AND at least one
                // user-created style key existing.
                RibbonControlIds.DescriptionLabel,
                RibbonControlIds.DateLabel,
                RibbonControlIds.CustomStyle,
                // R5.16a: the merged Chart group holds the dates and the scale;
                // the Size group holds the size dropdown and the margin pair.
                // Dropdowns are listed before edit boxes, and menus between the
                // two, because the query groups by element type rather than by
                // document order.
                RibbonControlIds.PlotTimeScale,
                RibbonControlIds.SizeDropdown,
                RibbonControlIds.Margin,
                RibbonControlIds.PlotStartDate,
                RibbonControlIds.PlotFinishDate,
                // R8.9: the custom width box is gated on the same workbook +
                // initialised fact plus Custom mode itself, so it joins the pinned
                // set. The owner ruling of 2026-11-27 puts the width box below the
                // margin row and below the live W/H measures, so it is now last in
                // document order. The height box was withdrawn with the
                // width-only ruling.
                RibbonControlIds.MarginCm,
                RibbonControlIds.SizeWidthCm,
            ],
            gatedIds);
    }

    [Fact]
    public void Undo_paste_is_gated_by_its_session_getter()
    {
        // R2.11f: the undo button is enabled only while PasteUndoSession holds the ids
        // the last paste wrote on the active chart, so it names its own getter and is
        // deliberately absent from the shared RibbonState truth table.
        string xml = Ribbon.GetCustomUI(WorkbookRibbonId)!;
        XDocument doc = XDocument.Parse(xml);
        XNamespace ns = NamespaceCustomUI2010;

        XElement undo = Assert.Single(
            doc.Descendants(ns + "button"),
            button => button.Attribute("id")?.Value == RibbonControlIds.UndoPaste);

        Assert.Equal("GetUndoPasteEnabled", undo.Attribute("getEnabled")?.Value);
        Assert.Equal("OnUndoPasteClick", undo.Attribute("onAction")?.Value);
    }

    /// <summary>
    /// No control or item id appears twice in the tab.
    /// </summary>
    /// <remarks>
    /// RibbonX ids are **global across the custom UI**, not scoped to their container, so
    /// two dropdowns may not both offer an item with the same id. The 2026-11-27 live
    /// load failed with "Custom UI Runtime Error ... The ID 'Custom' is duplicated" for
    /// exactly that reason: the Size dropdown's Custom item reused the margin dropdown's
    /// existing id. Every other ribbon pin checks an expected id, so only a global
    /// uniqueness check catches a collision between two lists.
    /// </remarks>
    [Fact]
    public void Ribbon_ids_are_unique_across_the_whole_tab()
    {
        XDocument doc = XDocument.Parse(Ribbon.GetCustomUI(WorkbookRibbonId)!);
        XNamespace ns = NamespaceCustomUI2010;

        string[] duplicates =
        [
            .. doc.Descendants()
                .Where(element => element.Name.Namespace == ns)
                .Select(element => (string?)element.Attribute("id"))
                .Where(id => !string.IsNullOrEmpty(id))
                .GroupBy(id => id!, StringComparer.Ordinal)
                .Where(group => group.Count() > 1)
                .Select(group => group.Key),
        ];

        Assert.Empty(duplicates);
    }

    /// <summary>
    /// The measure row is the width box plus the height label (owner ruling 2026-11-27).
    /// </summary>
    /// <remarks>
    /// R5.16a put two read-only labels here. The width label is gone: its box now stands in
    /// the same row, showing the preset's live width while disabled and the stored width
    /// while it is editable, which is the same row the owner asked for. The height stays a
    /// label because it is always an output.
    /// </remarks>
    [Fact]
    public void Plot_measure_row_is_the_width_box_and_the_height_label()
    {
        string xml = Ribbon.GetCustomUI(WorkbookRibbonId)!;
        XDocument doc = XDocument.Parse(xml);
        XNamespace ns = NamespaceCustomUI2010;

        Assert.Equal(
            ["GetPlotHeightLabel"],
            doc.Descendants(ns + "labelControl")
                .Select(element => element.Attribute("getLabel")?.Value)
                .Where(value => value == "GetPlotHeightLabel"));
        Assert.DoesNotContain(
            doc.Descendants(ns + "labelControl"),
            element => element.Attribute("id")?.Value == "lblPlotWidth");
        Assert.DoesNotContain(
            doc.Descendants(ns + "editBox"),
            element => element.Attribute("id")?.Value is "edtPlotWidth" or "edtPlotHeight");

        var service = new RibbonStateService();
        Assert.Equal("H", GanttRibbon.GetPlotHeightLabel(null, service));
        Assert.NotNull(GanttRibbon.GetSizeWidthCm(null, service));
    }

}
