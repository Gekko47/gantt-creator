using System.Globalization;
using System.Linq;
using System.Windows.Forms;
using System.Xml.Linq;
using ExcelDna.Integration.CustomUI;
using GanttCreator.Core;
using GanttCreator.Core.Logging;
using GanttCreator.Office;
using Moq;
using static GanttCreator.AddIn.Tests.RibbonTestSupport;
using static GanttCreator.AddIn.Tests.RibbonStateTestSupport;

namespace GanttCreator.AddIn.Tests;

/// <summary>
/// The ribbon's chart and plot controls: the Chart and Plot Size groups, the time-scale and margin
/// dropdowns, the size presets, the plot-date rows and the AUTO toggles.
/// </summary>
/// <remarks>
/// Split out of <see cref="GanttRibbonTests"/> in slice 8. It joins the same collection, so the
/// process-wide boundary and diagnostics singletons stay serialised with the rest of the family.
/// </remarks>
[Collection("diagnostics-service")]
public sealed class GanttRibbonChartTests
{
    [Fact]
    public void Chart_group_declares_start_finish_and_scale_rows()
    {
        // R5.16a: Plot Area and Plot Time Scale are one "Chart" group. Each
        // date is a single row — caption, box, then the Auto checkbox that
        // carries its own label — and the scale is the third row.
        string xml = Ribbon.GetCustomUI(WorkbookRibbonId)!;
        XDocument doc = XDocument.Parse(xml);
        XNamespace ns = NamespaceCustomUI2010;

        XElement group = doc.Descendants(ns + "group")
            .Single(element => element.Attribute("id")?.Value == RibbonControlIds.PlotAreaGroup);
        Assert.Equal("Chart", group.Attribute("label")?.Value);

        // R5.27: the date/scale rows and the size/margin rows are two vertical columns of
        // the same group, so each column's captions are pinned where they live rather than
        // as one flat list. The checks below stay scoped to the group and are unchanged.
        XElement dates = Assert.Single(
            group.Elements(ns + "box"),
            element => (string?)element.Attribute("id") == "boxChartDates");
        Assert.Equal("vertical", (string?)dates.Attribute("boxStyle"));
        Assert.Equal(
            ["lblPlotStartDate", "lblPlotFinishDate", "lblPlotTimeScale"],
            dates.Descendants(ns + "labelControl").Select(element => element.Attribute("id")?.Value));

        XElement size = Assert.Single(
            group.Elements(ns + "box"),
            element => (string?)element.Attribute("id") == "boxChartSize");
        Assert.Equal("vertical", (string?)size.Attribute("boxStyle"));
        // R5.27 increment 3 (owner ruling 2026-12-08): the lblSize/lblMargin captions are
        // retired; the two values project through their split primaries, and only the two
        // stacked dimension readouts remain labelControls. Successor to the old four-label
        // list; it pins the absence of the captions in the same assertion.
        Assert.Equal(
            ["lblPlotWidth", "lblPlotHeight"],
            size.Descendants(ns + "labelControl").Select(element => element.Attribute("id")?.Value));
        Assert.DoesNotContain(
            size.Descendants(ns + "labelControl"),
            element => element.Attribute("id")?.Value is "lblSize" or "lblMargin");

        XElement startCheck = group.Descendants(ns + "checkBox")
            .Single(element => element.Attribute("id")?.Value == "chkPlotStartAuto");
        Assert.Equal("Auto", startCheck.Attribute("label")?.Value);
        Assert.Equal("GetPlotStartAuto", startCheck.Attribute("getPressed")?.Value);
        Assert.Equal("OnPlotStartAutoClick", startCheck.Attribute("onAction")?.Value);

        XElement finishCheck = group.Descendants(ns + "checkBox")
            .Single(element => element.Attribute("id")?.Value == "chkPlotFinishAuto");
        Assert.Equal("Auto", finishCheck.Attribute("label")?.Value);
        Assert.Equal("GetPlotFinishAuto", finishCheck.Attribute("getPressed")?.Value);
        Assert.Equal("OnPlotFinishAutoClick", finishCheck.Attribute("onAction")?.Value);

        XElement startBox = group.Descendants(ns + "editBox")
            .Single(element => element.Attribute("id")?.Value == "edtPlotStartDate");
        Assert.Equal("GetPlotStartDate", startBox.Attribute("getText")?.Value);
        Assert.Equal("GetPlotStartDateEnabled", startBox.Attribute("getEnabled")?.Value);
        Assert.Equal("OnPlotStartDateChange", startBox.Attribute("onChange")?.Value);

        // The box is sized for the default display format dd-mmm-yy.
        Assert.Equal("dd-mmm-yy", startBox.Attribute("sizeString")?.Value);

        XElement finishBox = group.Descendants(ns + "editBox")
            .Single(element => element.Attribute("id")?.Value == "edtPlotFinishDate");
        Assert.Equal("GetPlotFinishDate", finishBox.Attribute("getText")?.Value);
        Assert.Equal("GetPlotFinishDateEnabled", finishBox.Attribute("getEnabled")?.Value);
        Assert.Equal("OnPlotFinishDateChange", finishBox.Attribute("onChange")?.Value);
        Assert.Equal("dd-mmm-yy", finishBox.Attribute("sizeString")?.Value);
    }

    [Fact]
    public void Chart_group_declares_the_time_scale_dropdown()
    {
        // R5.2: the lower band's calendar unit is a closed set
        // (month/quarter/week — the year is the fixed upper band,
        // so a Year lower band would duplicate it). R5.12 folds the
        // month band's two label forms into the same dropdown as two
        // Month rows, so one control selects the scale AND the form
        // and there is nothing to grey out: every row the dropdown
        // offers is a pair the catalogue reader accepts.
        // R5.16a: the dropdown lives in the merged Chart group.
        string xml = Ribbon.GetCustomUI(WorkbookRibbonId)!;
        XDocument doc = XDocument.Parse(xml);
        XNamespace ns = NamespaceCustomUI2010;

        XElement group = doc.Descendants(ns + "group")
            .Single(element => element.Attribute("id")?.Value == RibbonControlIds.PlotAreaGroup);
        Assert.Equal("Chart", group.Attribute("label")?.Value);

        // One dropdown, not two: the label form is a row of the scale
        // dropdown, so there is no second control to keep in step.
        XElement dropdown = group.Descendants(ns + "dropDown")
            .Single(element => element.Attribute("id")?.Value == "ddnPlotTimeScale");
        Assert.Equal("GetTimeScale", dropdown.Attribute("getSelectedItemIndex")?.Value);
        Assert.Null(dropdown.Attribute("getSelectedIndex"));
        Assert.Equal("GetEnabled", dropdown.Attribute("getEnabled")?.Value);
        Assert.Equal("OnTimeScaleChange", dropdown.Attribute("onAction")?.Value);

        // R5.27 increment 3 (owner ruling 2026-12-08): the output-size and margin controls
        // are split buttons whose menus are plain preset rows, so the group declares
        // exactly one dropDown — the time scale — and no gallery at all. This is stronger
        // than the old three-drop-down pin: a second drop-down and a stray gallery both fail.
        Assert.Equal(
            [RibbonControlIds.PlotTimeScale],
            group.Descendants(ns + "dropDown").Select(element => element.Attribute("id")?.Value));
        Assert.Empty(group.Descendants(ns + "gallery"));
        Assert.Single(
            group.Descendants(ns + "dropDown"),
            element => (string?)element.Attribute("onAction") == "OnTimeScaleChange");

        Assert.Equal(
            ["Month (MM)", "Month (MMM)", "Quarter", "Week"],
            dropdown.Descendants(ns + "item").Select(element => element.Attribute("label")?.Value).ToList());

        // The ids are what the commit path parses: the scale name, with the
        // label form suffixed after a hyphen on the two month rows. A
        // display-only label would be refused at commit time, so the id
        // encoding is part of the contract.
        Assert.Equal(
            ["Month-MM", "Month-MMM", "Quarter", "Week"],
            dropdown.Descendants(ns + "item").Select(element => element.Attribute("id")?.Value).ToList());
    }

    [Fact]
    public void Chart_size_column_declares_size_and_margin_splits_and_live_readouts()
    {
        // R5.27 increment 3 (owner instruction 2026-12-08): the size column is two split
        // rows and one stacked read-out column. Each primary names its current value, the
        // two retired captions are gone, and no editable control remains in the column.
        // R5.27: the retired "Size" group folded into Chart, so the container under test is
        // the boxChartSize column inside grpPlotArea, not a group of its own.
        string xml = Ribbon.GetCustomUI(WorkbookRibbonId)!;
        XDocument doc = XDocument.Parse(xml);
        XNamespace ns = NamespaceCustomUI2010;

        XElement group = Assert.Single(
            doc.Descendants(ns + "box"),
            element => element.Attribute("id")?.Value == "boxChartSize");
        Assert.Equal("vertical", group.Attribute("boxStyle")?.Value);
        Assert.Equal(
            RibbonControlIds.PlotAreaGroup,
            group.Parent?.Attribute("id")?.Value);

        // The two caption labels are retired: the closed-state value lives on the split
        // primary (asserted below), so no second label can disagree with it.
        Assert.DoesNotContain(
            group.Descendants(ns + "labelControl"),
            element => element.Attribute("id")?.Value is "lblSize" or "lblMargin");

        // The two dimensions are read-only labels stacked in one vertical box.
        XElement readouts = Assert.Single(
            group.Elements(ns + "box"),
            element => element.Attribute("id")?.Value == "boxPlotReadouts");
        Assert.Equal("vertical", readouts.Attribute("boxStyle")?.Value);
        Assert.Equal(
            [RibbonControlIds.PlotWidthLabel, RibbonControlIds.PlotHeight],
            readouts.Elements(ns + "labelControl").Select(element => element.Attribute("id")?.Value));
        Assert.Equal(
            ["GetPlotWidthLabel", "GetPlotHeightLabel"],
            readouts.Elements(ns + "labelControl").Select(element => element.Attribute("getLabel")?.Value));

        // The retirement is pinned as an absence: the two edit boxes and every caption
        // that only described them must not reappear.
        Assert.Empty(group.Descendants(ns + "editBox"));
        Assert.DoesNotContain(
            group.Descendants(ns + "labelControl"),
            element => element.Attribute("id")?.Value
                is "lblSizeWidth" or "lblSizeWidthUnit" or "lblMarginUnit");

        // R5.27 increment 3: Size is a split whose menu is the flat preset list. The
        // primary names the current size and opens the form; every row is a plain button
        // whose id is the durable SizePreset key, so one 1-argument handler needs no index.
        Assert.Empty(group.Descendants(ns + "gallery"));
        XElement sizeSplit = Assert.Single(
            group.Descendants(ns + "splitButton"),
            element => element.Attribute("id")?.Value == RibbonControlIds.SizeSplit);
        Assert.Equal("large", sizeSplit.Attribute("size")?.Value);
        Assert.Equal("GetEnabled", sizeSplit.Attribute("getEnabled")?.Value);
        XElement sizePrimary = Assert.Single(sizeSplit.Elements(ns + "button"));
        Assert.Equal(RibbonControlIds.SizeSetup, sizePrimary.Attribute("id")?.Value);
        Assert.Equal("GetSizeCaptionLabel", sizePrimary.Attribute("getLabel")?.Value);
        Assert.Equal("OnPageSetupClick", sizePrimary.Attribute("onAction")?.Value);
        // R5.27 icon refinement increment 3: the picture follows the stored preset.
        Assert.Equal("GetSizeImage", sizePrimary.Attribute("getImage")?.Value);
        Assert.Null(sizePrimary.Attribute("size"));

        XElement sizeMenu = Assert.Single(sizeSplit.Elements(ns + "menu"));
        Assert.Equal(RibbonControlIds.SizeMenu, sizeMenu.Attribute("id")?.Value);
        // The four fixed rows carry the durable SizePreset keys; the Custom row cannot,
        // because RibbonX ids are global and the margin menu already owns "Custom".
        Assert.Equal(
            ["A4Portrait", "A4Landscape", "Presentation16x9", "Presentation4x3", RibbonControlIds.SizeCustomItem],
            sizeMenu.Elements(ns + "button").Select(element => element.Attribute("id")?.Value));
        Assert.Equal(
            ["sepSizeCustom"],
            sizeMenu.Elements(ns + "menuSeparator").Select(element => element.Attribute("id")?.Value));
        Assert.All(
            sizeMenu.Elements(ns + "button"),
            row => Assert.Equal("OnPresetRowPick", row.Attribute("onAction")?.Value));

        XElement marginSplit = Assert.Single(
            group.Descendants(ns + "splitButton"),
            element => element.Attribute("id")?.Value == RibbonControlIds.MarginSplit);
        Assert.Equal("large", marginSplit.Attribute("size")?.Value);
        // R5.28 increment 4 (owner ruling D1, 2026-12-08): the whole split carries the
        // margin gate, so the arrow cannot open a menu of four dead rows in custom size.
        Assert.Equal("GetMarginEnabled", marginSplit.Attribute("getEnabled")?.Value);
        XElement marginPrimary = Assert.Single(marginSplit.Elements(ns + "button"));
        Assert.Equal(RibbonControlIds.MarginSetup, marginPrimary.Attribute("id")?.Value);
        Assert.Equal("GetMarginCaptionLabel", marginPrimary.Attribute("getLabel")?.Value);
        Assert.Equal("OnPageSetupClick", marginPrimary.Attribute("onAction")?.Value);
        Assert.Equal("GetGlyph", marginPrimary.Attribute("getImage")?.Value);
        Assert.Null(marginPrimary.Attribute("size"));

        XElement marginMenu = Assert.Single(marginSplit.Elements(ns + "menu"));
        Assert.Equal(RibbonControlIds.MarginMenu, marginMenu.Attribute("id")?.Value);
        Assert.Equal(
            [.. RibbonControlIds.MarginPresetRowIds, RibbonControlIds.MarginCustomItem],
            marginMenu.Elements(ns + "button").Select(element => element.Attribute("id")?.Value));
        Assert.Equal(
            ["sepMarginCustom"],
            marginMenu.Elements(ns + "menuSeparator").Select(element => element.Attribute("id")?.Value));
        Assert.All(
            marginMenu.Elements(ns + "button"),
            row => Assert.Equal("OnPresetRowPick", row.Attribute("onAction")?.Value));
        var marginLabels = marginMenu.Elements(ns + "button")
            .Select(element => element.Attribute("label")?.Value)
            .ToList();
        Assert.Equal(
            ["Narrow (0.635 cm)", "Normal (1.78 cm)", "Wide (2.54 cm)", "Custom margin..."],
            marginLabels);

        // R8.9 is width-only: the withdrawn height box and the custom readout must not
        // reappear. Pinning their absence is what makes a re-introduction a test failure
        // rather than a silent extra control.
        Assert.DoesNotContain(
            group.Descendants(ns + "editBox"),
            element => (string?)element.Attribute("id") == "edtSizeHeightCm");
        Assert.DoesNotContain(
            group.Descendants(ns + "labelControl"),
            element => (string?)element.Attribute("id") == "lblCustomSize");
    }

    /// <summary>
    /// The time-scale commit path forwards the selected item id: an exact
    /// ordinal match persists the scale, so the dropdown and the stored setting
    /// cannot disagree. The routing itself needs no workbook.
    /// </summary>
    [Fact]
    public void OnTimeScaleChange_forwards_the_selected_scale_to_the_service()
    {
        var service = new RibbonStateService();
        service.SetCatalogueWriter(null);

        GanttRibbon.OnTimeScaleChange(null, "Week", service);

        Assert.Equal(GanttTimeScale.Week, service.GetTimeScale());
    }

    [Fact]
    public void OnDurationModeClick_sets_the_named_mode_and_ignores_a_deactivation()
    {
        // R5.25: the menu holds two toggles that must always name exactly one mode. A press
        // carries that toggle's mode; an unpress carries none, because Excel only reports a
        // false state for the row the user clicked, not for a radio sibling it deactivated.
        var service = new RibbonStateService();
        service.SetCatalogueWriter(null);

        Assert.Equal(GanttDurationMode.CalendarDays, service.GetDurationMode());

        GanttRibbon.OnDurationModeClick(RibbonControlIds.DurationModeWorking, pressed: true, service);
        Assert.Equal(GanttDurationMode.WorkingDays, service.GetDurationMode());

        GanttRibbon.OnDurationModeClick(RibbonControlIds.DurationModeCalendar, pressed: false, service);
        Assert.Equal(GanttDurationMode.WorkingDays, service.GetDurationMode());

        GanttRibbon.OnDurationModeClick(RibbonControlIds.DurationModeCalendar, pressed: true, service);
        Assert.Equal(GanttDurationMode.CalendarDays, service.GetDurationMode());

        GanttRibbon.OnDurationModeClick("spbDurationMode", pressed: true, service);
        Assert.Equal(GanttDurationMode.CalendarDays, service.GetDurationMode());
    }

    /// <summary>
    /// A deactivating toggle click changes no mode, but it must repaint all three controls.
    /// </summary>
    /// <remarks>
    /// A menu <c>toggleButton</c> is independent rather than a radio member, so Excel hands the
    /// handler "unpressed" when the user clicks the mode that is already active. Without the
    /// repaint the menu is left showing a pair with no active member (live defect 2026-12-02).
    /// </remarks>
    [Fact]
    public void A_deactivating_duration_toggle_repaints_the_three_controls()
    {
        var ribbon = new Mock<IRibbonUI>();
        RibbonStateService service = Arm(
            new TestExcelApplicationAdapter { ActiveWorkbook = true },
            ribbon: ribbon.Object);
        ribbon.Invocations.Clear();

        GanttRibbon.OnDurationModeClick(RibbonControlIds.DurationModeWorking, pressed: false, service);

        ribbon.Verify(r => r.InvalidateControl(RibbonControlIds.DurationModePrimary), Times.Once);
        ribbon.Verify(r => r.InvalidateControl(RibbonControlIds.DurationModeCalendar), Times.Once);
        ribbon.Verify(r => r.InvalidateControl(RibbonControlIds.DurationModeWorking), Times.Once);
        Assert.Equal(GanttDurationMode.CalendarDays, service.GetDurationMode());
    }

    /// <summary>
    /// Asking for the mode the chart already shows writes nothing and still repaints.
    /// </summary>
    /// <remarks>
    /// Excel caches <c>getLabel</c> and <c>getPressed</c> from the last invalidation, so a ribbon
    /// left showing the wrong mode can only recover if the no-op request repaints the trio.
    /// </remarks>
    [Fact]
    public void Asking_for_the_current_duration_mode_repaints_without_a_write()
    {
        var ribbon = new Mock<IRibbonUI>();
        RibbonStateService service = Arm(
            new TestExcelApplicationAdapter { ActiveWorkbook = true },
            ribbon: ribbon.Object);
        var writer = new Mock<IConfigCatalogueWriter>(MockBehavior.Strict);
        service.SetCatalogueWriter(writer.Object);
        ribbon.Invocations.Clear();

        GanttRibbon.OnDurationModeClick(RibbonControlIds.DurationModeCalendar, pressed: true, service);

        writer.VerifyNoOtherCalls();
        ribbon.Verify(r => r.InvalidateControl(RibbonControlIds.DurationModePrimary), Times.Once);
    }

    /// <summary>
    /// The two Month rows commit the scale AND the label form together, so one
    /// selection is what reaches storage: the dropdown and the stored setting
    /// cannot disagree on whether the band shows 01 or Jan.
    /// </summary>
    [Fact]
    public void OnTimeScaleChange_commits_the_month_label_form_with_the_scale()
    {
        var service = new RibbonStateService();
        service.SetCatalogueWriter(null);

        GanttRibbon.OnTimeScaleChange(null, "Month-MM", service);

        Assert.Equal(GanttTimeScale.Month, service.GetTimeScale());
        Assert.Equal(GanttPeriodLabelFormat.MM, service.GetPeriodLabelFormat());

        GanttRibbon.OnTimeScaleChange(null, "Month-MMM", service);

        Assert.Equal(GanttTimeScale.Month, service.GetTimeScale());
        Assert.Equal(GanttPeriodLabelFormat.MMM, service.GetPeriodLabelFormat());
    }

    /// <summary>
    /// A suffix-less id names the scale only, so the service supplies the
    /// scale's canonical form. Quarter and Week therefore land on their own
    /// format even when a month form was stored a moment earlier.
    /// </summary>
    [Fact]
    public void OnTimeScaleChange_normalises_the_format_for_a_suffix_less_scale()
    {
        var service = new RibbonStateService();
        service.SetCatalogueWriter(null);
        GanttRibbon.OnTimeScaleChange(null, "Month-MM", service);

        GanttRibbon.OnTimeScaleChange(null, "Quarter", service);

        Assert.Equal(GanttTimeScale.Quarter, service.GetTimeScale());
        Assert.Equal(GanttPeriodLabelFormat.Quarter, service.GetPeriodLabelFormat());
    }

    /// <summary>
    /// An id the closed-set parsers refuse leaves the stored pair untouched: an
    /// unknown scale, an unknown format, and a format the named scale cannot
    /// carry are all refused rather than defaulted, so a mistyped or stale
    /// selection cannot silently redraw the period band.
    /// </summary>
    [Fact]
    public void OnTimeScaleChange_refuses_an_unusable_selection()
    {
        var service = new RibbonStateService();
        service.SetCatalogueWriter(null);
        GanttRibbon.OnTimeScaleChange(null, "Month-MMM", service);

        GanttRibbon.OnTimeScaleChange(null, "Year", service);
        GanttRibbon.OnTimeScaleChange(null, "Month-mmm", service);
        GanttRibbon.OnTimeScaleChange(null, "Month-Quarter", service);
        GanttRibbon.OnTimeScaleChange(null, "Quarter-MM", service);
        GanttRibbon.OnTimeScaleChange(null, string.Empty, service);

        Assert.Equal(GanttTimeScale.Month, service.GetTimeScale());
        Assert.Equal(GanttPeriodLabelFormat.MMM, service.GetPeriodLabelFormat());
    }

    /// <summary>
    /// The getter's selected index is derived from the PAIR, and it is the
    /// exact inverse of the id parse: each of the four rows round-trips, so the
    /// highlighted row can never disagree with the committed setting. Without
    /// this the getter would return the bare scale ordinal and the Month rows
    /// would both highlight the first one.
    /// </summary>
    [Fact]
    public void GetTimeScale_maps_each_selection_to_its_own_row()
    {
        var service = new RibbonStateService();
        service.SetCatalogueWriter(null);

        GanttRibbon.OnTimeScaleChange(null, "Month-MM", service);
        Assert.Equal(0, GanttRibbon.GetTimeScale(null, service));

        GanttRibbon.OnTimeScaleChange(null, "Month-MMM", service);
        Assert.Equal(1, GanttRibbon.GetTimeScale(null, service));

        GanttRibbon.OnTimeScaleChange(null, "Quarter", service);
        Assert.Equal(2, GanttRibbon.GetTimeScale(null, service));

        GanttRibbon.OnTimeScaleChange(null, "Week", service);
        Assert.Equal(3, GanttRibbon.GetTimeScale(null, service));
    }

    /// <summary>
    /// The margin commit path forwards the selected item id through the closed-set
    /// parser: an exact ordinal match persists the preset, so the gallery and the stored
    /// setting cannot disagree.
    /// </summary>
    [Fact]
    public void OnMarginChange_forwards_the_selected_margin_to_the_service()
    {
        var service = new RibbonStateService();
        service.SetCatalogueWriter(null);

        GanttRibbon.OnMarginChange(null, "Wide", service);

        Assert.Equal(GanttPlotMargin.Wide, service.GetMargin());
    }

    /// <summary>
    /// R5.27 increment 3: the Custom item opens the Page setup form on the Margin
    /// section with Custom preselected instead of switching the stored margin
    /// immediately. The form's OK is the only writer, so a cancelled dialog leaves the
    /// stored preset untouched.
    /// </summary>
    [Fact]
    public void OnMarginChange_custom_opens_the_page_setup_form_on_the_margin_section()
    {
        var service = new StubPageSetupDialogService();

        GanttRibbon.OnMarginChange(null, "Custom", service);

        Assert.Equal(PageSetupSection.Margin, service.OpenedSection);
        Assert.True(service.OpenedSelectCustom);
        Assert.Equal(GanttPlotMargins.Default, service.GetMargin());
    }

    /// <summary>
    /// An unknown item id is refused by the closed-set parser,
    /// so the stored margin preset is untouched.
    /// </summary>
    [Fact]
    public void OnMarginChange_refuses_an_unknown_margin_id()
    {
        var service = new RibbonStateService();
        service.SetCatalogueWriter(null);
        service.SetMargin(GanttPlotMargin.Normal);

        GanttRibbon.OnMarginChange(null, "Narrow-ish", service);

        Assert.Equal(GanttPlotMargin.Normal, service.GetMargin());
    }

    /// <summary>
    /// The size handler forwards the chosen item id and never reads the control's own id.
    /// The item id selects the preset, so choosing A4 landscape stores it and the
    /// width/height displays and the next Refresh agree. The control's own id is
    /// deliberately a different value here: the contract is the item id, and reading
    /// <c>control.Id</c> was the live defect this test now prevents. R5.27 increment 3
    /// replaces the gallery's id with the size menu's id on the control, not on the id.
    /// </summary>
    [Fact]
    public void OnSizeChange_routes_the_selected_item_id_to_the_service()
    {
        var service = new RibbonStateService();
        service.SetCatalogueWriter(null);
        var control = new Mock<IRibbonControl>();
        control.SetupGet(c => c.Id).Returns(RibbonControlIds.SizeMenu);

        GanttRibbon.OnSizeChange(control.Object, "A4Landscape", service);

        Assert.Equal(SizePresets.A4Landscape, service.GetPreset());
    }

    /// <summary>
    /// An unknown item id is refused — never defaulted to a preset —
    /// so a mistyped or renamed item cannot silently render the chart on
    /// the wrong paper: the stored preset is untouched.
    /// </summary>
    [Fact]
    public void OnSizeChange_refuses_an_unknown_item_id()
    {
        var service = new RibbonStateService();
        service.SetCatalogueWriter(null);
        service.SetPreset(SizePresets.A4Landscape);
        var control = new Mock<IRibbonControl>();
        control.SetupGet(c => c.Id).Returns(RibbonControlIds.SizeMenu);

        GanttRibbon.OnSizeChange(control.Object, "A3", service);

        Assert.Equal(SizePresets.A4Landscape, service.GetPreset());
    }

    /// <summary>
    /// R5.27 increment 3: the Size gallery's Custom item opens the Page setup form on
    /// the Size section with Custom preselected; the form's width prefill is the live
    /// composition width, which is the behaviour SetCustomSizeMode provided.
    /// </summary>
    [Fact]
    public void OnSizeChange_custom_opens_the_page_setup_form_on_the_size_section()
    {
        var service = new StubPageSetupDialogService();

        GanttRibbon.OnSizeChange(null, RibbonControlIds.SizeCustomItem, service);

        Assert.Equal(PageSetupSection.Size, service.OpenedSection);
        Assert.True(service.OpenedSelectCustom);
        Assert.False(service.IsCustomSize());
    }

    /// <summary>R8.9: the Custom row is the fifth item in the size menu.</summary>
    [Fact]
    public void GetSize_reports_the_custom_item_in_custom_mode()
    {
        var service = new RibbonStateService();
        service.SetCatalogueWriter(null);
        service.SetCustomSizeMode();

        Assert.Equal(SizePresets.All.Count, GanttRibbon.GetSize(null, service));
    }

    /// <summary>
    /// R5.28 increment 4 (owner ruling D1, 2026-12-08): a custom size disables the WHOLE
    /// margin split - primary and arrow - because a menu the user cannot act on is dead
    /// weight. The Size split stays live in both states and is the escape from custom size.
    /// Replaces the increment-3 fact that pinned the primary as the always-live escape.
    /// </summary>
    [Fact]
    public void Custom_mode_disables_the_whole_margin_split_and_keeps_the_size_split_live()
    {
        RibbonStateService service = ArmedWithTableRead(
            new TestExcelApplicationAdapter { ActiveWorkbook = true },
            GanttTableReadOutcome.Ok([Row(1, "As-Planned Activity")], configurationPresent: true));
        service.SetCatalogueWriter(null);
        try
        {
            service.SetPreset(SizePresets.A4Portrait);
            Assert.True(GanttRibbon.GetMarginEnabled(null, service));
            Assert.True(service.GetEnabled(RibbonControlIds.SizeSplit));
            Assert.True(service.GetEnabled(RibbonControlIds.SizeSetup));

            service.SetCustomSizeMode();

            Assert.False(GanttRibbon.GetMarginEnabled(null, service));
            Assert.True(service.GetEnabled(RibbonControlIds.SizeSplit));
            Assert.True(service.GetEnabled(RibbonControlIds.SizeSetup));

            // The XML binds the whole split, not only its primary. A rename back to the
            // shared GetEnabled would reopen the dead menu with every predicate test green.
            XDocument doc = XDocument.Parse(Ribbon.GetCustomUI("Microsoft.Excel.Workbook")!);
            XNamespace ns = doc.Root!.Name.Namespace;
            XElement marginSplit = Assert.Single(
                doc.Descendants(ns + "splitButton"),
                element => (string?)element.Attribute("id") == RibbonControlIds.MarginSplit);
            Assert.Equal("GetMarginEnabled", (string?)marginSplit.Attribute("getEnabled"));
            XElement marginPrimary = Assert.Single(marginSplit.Elements(ns + "button"));
            Assert.Equal(RibbonControlIds.MarginSetup, (string?)marginPrimary.Attribute("id"));
            Assert.Equal("GetMarginEnabled", (string?)marginPrimary.Attribute("getEnabled"));
        }
        finally
        {
            RibbonStateService.Reset();
        }
    }

    /// <summary>
    /// R5.27 increment 3: both split primaries route to the one Page setup command and
    /// choose the section from the control id. The stub answers Cancel, so the fact also
    /// proves the command path mutates nothing until OK.
    /// </summary>
    [Fact]
    public void OnPageSetupClick_routes_each_primary_to_its_section()
    {
        var service = new StubPageSetupDialogService();
        var size = new Mock<IRibbonControl>();
        size.SetupGet(c => c.Id).Returns(RibbonControlIds.SizeSetup);
        var margin = new Mock<IRibbonControl>();
        margin.SetupGet(c => c.Id).Returns(RibbonControlIds.MarginSetup);

        GanttRibbon.OnPageSetupClick(size.Object, service);
        Assert.Equal(PageSetupSection.Size, service.OpenedSection);
        Assert.False(service.OpenedSelectCustom);

        GanttRibbon.OnPageSetupClick(margin.Object, service);
        Assert.Equal(PageSetupSection.Margin, service.OpenedSection);
        Assert.False(service.OpenedSelectCustom);
        Assert.Equal(2, service.Calls);
    }

    /// <summary>
    /// R5.27 increment 3 positive control: the one menu-row handler routes a size id to
    /// the size setter, a margin id to the margin setter, and the two Custom rows to the
    /// Page setup form on the matching section. The row id is the only input, so no index
    /// table can disagree with the menu.
    /// </summary>
    [Fact]
    public void OnPresetRowPick_routes_size_margin_and_custom_rows()
    {
        var service = new StubPageSetupDialogService();
        service.SetCatalogueWriter(null);

        GanttRibbon.OnPresetRowPick(PresetRow("A4Landscape"), service);
        Assert.Equal(SizePresets.A4Landscape, service.GetPreset());

        GanttRibbon.OnPresetRowPick(PresetRow("Wide"), service);
        Assert.Equal(GanttPlotMargin.Wide, service.GetMargin());

        GanttRibbon.OnPresetRowPick(PresetRow(RibbonControlIds.SizeCustomItem), service);
        Assert.Equal(PageSetupSection.Size, service.OpenedSection);
        Assert.True(service.OpenedSelectCustom);

        GanttRibbon.OnPresetRowPick(PresetRow(RibbonControlIds.MarginCustomItem), service);
        Assert.Equal(PageSetupSection.Margin, service.OpenedSection);
        Assert.True(service.OpenedSelectCustom);
        Assert.Equal(2, service.Calls);
    }

    /// <summary>The ribbon control a preset menu row passes to the shared handler.</summary>
    private static IRibbonControl PresetRow(string id)
    {
        var control = new Mock<IRibbonControl>();
        control.SetupGet(item => item.Id).Returns(id);
        return control.Object;
    }

    /// <summary>
    /// Test double for the two page-setup entry points: answers the dialog with Cancel
    /// instead of running a WinForms message loop, and records the section it was asked
    /// to open.
    /// </summary>
    private sealed class StubPageSetupDialogService : RibbonStateService
    {
        public PageSetupSection? OpenedSection { get; private set; }

        public bool? OpenedSelectCustom { get; private set; }

        public int Calls { get; private set; }

        protected override DialogResult ShowPageSetupDialog(PageSetupForm dialog)
        {
            Calls++;
            OpenedSection = dialog.Section;
            OpenedSelectCustom = dialog.SelectCustomOnOpen;
            return DialogResult.Cancel;
        }
    }

    /// <summary>
    /// The preset pressed-state getter marks the active preset:
    /// the control whose id names the stored preset reports
    /// pressed, and every other preset button reports not
    /// pressed, so exactly one preset reads as active at a
    /// time. The comparison is by durable key, so a preset
    /// record compared by reference would misreport.
    /// </summary>
    [Fact]
    public void GetSize_projects_the_stored_preset_onto_the_item_list()
    {
        // The item list mirrors SizePresets.All, so the selected index is a
        // projection of the stored preset rather than a second list.
        var service = new RibbonStateService();
        service.SetCatalogueWriter(null);

        service.SetPreset(SizePresets.Presentation16x9);
        Assert.Equal(2, GanttRibbon.GetSize(null, service));

        // A workbook that names no preset reports the first item, because
        // Excel has no "nothing selected" state for this callback.
        var empty = new RibbonStateService();
        empty.SetCatalogueWriter(null);
        Assert.Equal(0, GanttRibbon.GetSize(null, empty));
    }

    /// <summary>
    /// The live defect of 2026-11-13: on a blank sheet <c>GetSize</c> returned
    /// -1, and Excel rejected it with "The callback function GetSize on control
    /// ddnSize returned an invalid value". Every reachable state must name a real
    /// item, including the state where no workbook, table, or preset exists; the
    /// menu's preset rows are the items that index resolves against.
    /// </summary>
    [Fact]
    public void GetSize_never_returns_an_negative_index()
    {
        var unarmed = new RibbonStateService();
        unarmed.SetCatalogueWriter(null);

        int index = GanttRibbon.GetSize(null, unarmed);

        Assert.InRange(index, 0, SizePresets.All.Count - 1);
    }

    /// <summary>
    /// The size menu's rows <em>are</em> the fixed catalogue in order, followed by the
    /// single runtime Custom row. A row added to one without the other would let
    /// <c>GetSize</c> name an index the menu cannot resolve — the same "invalid value"
    /// the host reported for a negative index.
    /// </summary>
    /// <remarks>
    /// Successor to `The_size_dropdown_items_are_the_size_preset_catalogue_in_order`, then
    /// to its gallery form. The element changed twice (dropDown -> gallery -> menu rows);
    /// the ids, the order and the "GetSize must resolve every row" contract are identical,
    /// and the row-id equality is the same assertion against the shipped list.
    /// </remarks>
    [Fact]
    public void The_size_menu_rows_are_the_size_preset_catalogue_in_order()
    {
        XDocument document = XDocument.Parse(Ribbon.GetCustomUI(WorkbookRibbonId)!);
        XNamespace ns = document.Root!.Name.Namespace;
        string[] itemIds =
        [
            .. document.Descendants(ns + "menu")
                .Where(menu => (string?)menu.Attribute("id") == RibbonControlIds.SizeMenu)
                .SelectMany(menu => menu.Elements(ns + "button"))
                .Select(item => (string?)item.Attribute("id") ?? string.Empty),
        ];

        Assert.Equal([.. SizePresets.All.Select(preset => preset.Key), RibbonControlIds.SizeCustomItem], itemIds);
    }

    /// <summary>
    /// The edit-box commit path forwards the edited text: an exact dd/MM/yyyy
    /// commit persists the normalised date; the routing itself needs no workbook.
    /// </summary>
    [Fact]
    public void OnPlotStartDateChange_forwards_the_edited_text_to_the_service()
    {
        var service = new RibbonStateService();
        service.SetCatalogueWriter(null);

        GanttRibbon.OnPlotStartDateChange(null, "15-Mar-26", service);

        Assert.Equal("15-Mar-26", service.GetPlotStartDate());
        Assert.False(service.IsPlotStartAuto());
    }

    /// <summary>
    /// The setter re-invalidates exactly its own row — the date box, the calendar
    /// button and the Auto box — and never the whole tab, so the clicked control
    /// repaints from the new snapshot at the cost of three getter queries instead
    /// of every getter on the ribbon (R5.1a C3).
    /// </summary>
    [Fact]
    public void SetPlotStartAuto_invalidates_only_the_start_row()
    {
        var ribbon = new Mock<IRibbonUI>();
        var service = new RibbonStateService();
        service.SetCatalogueWriter(null);
        service.SetRibbon(ribbon.Object);

        service.SetPlotStartAuto(true);

        Assert.Equal(
            [
                RibbonControlIds.PlotStartDate,
                RibbonControlIds.PlotStartCalendar,
                RibbonControlIds.PlotStartAuto,
            ],
            RibbonInvalidatedIds(ribbon));
        Assert.Equal(
            0,
            ribbon.Invocations.Count(invocation => invocation.Method.Name == nameof(IRibbonUI.Invalidate)));
    }

    /// <summary>The finish-end analogue: one commit, three row controls, no blanket invalidate.</summary>
    [Fact]
    public void SetPlotFinishAuto_invalidates_only_the_finish_row()
    {
        var ribbon = new Mock<IRibbonUI>();
        var service = new RibbonStateService();
        service.SetCatalogueWriter(null);
        service.SetRibbon(ribbon.Object);

        service.SetPlotFinishAuto(true);

        Assert.Equal(
            [
                RibbonControlIds.PlotFinishDate,
                RibbonControlIds.PlotFinishCalendar,
                RibbonControlIds.PlotFinishAuto,
            ],
            RibbonInvalidatedIds(ribbon));
        Assert.Equal(
            0,
            ribbon.Invocations.Count(invocation => invocation.Method.Name == nameof(IRibbonUI.Invalidate)));
    }
    /// <summary>
    /// Positive for the true-bounds display: with both ends AUTO and event
    /// data present, the boxes show the month-snapped chart bounds Refresh
    /// renders (01-Mar-26–30-Apr-26 for 10 Mar–31 Mar spans with the
    /// default 3-day pad), not the raw padded data extent (07/03–03/04).
    /// </summary>
    [Fact]
    public void Plot_date_getters_show_the_true_chart_bounds_in_auto_mode()
    {
        var service = new RibbonStateService();
        service.SetCatalogueWriter(null);
        var catalogue = new Mock<IConfigCatalogueReader>();
        _ = catalogue.Setup(r => r.Read()).Returns(ConfigReadOutcome.Ok(
            "wb",
            new Dictionary<string, string>
            {
                ["PlotStartMode"] = "DataRange",
                ["PlotFinishMode"] = "DataRange",
                ["PlotStartDate"] = string.Empty,
                ["PlotFinishDate"] = string.Empty,
            },
            GanttStyleRegistry.Empty, new Dictionary<string, double>()));
        service.SetCatalogueReader(catalogue.Object);
        var table = new Mock<IGanttTableReader>();
        _ = table.Setup(r => r.Read(It.IsAny<GanttChartRef?>())).Returns(GanttTableReadOutcome.Ok(
        [
            PlotBoundsRow(1, "10/03/2026", "31/03/2026"),
        ]));
        service.SetTableReader(table.Object);

        service.Refresh();

        Assert.Equal("01-Mar-26", service.GetPlotStartDate());
        Assert.Equal("30-Apr-26", service.GetPlotFinishDate());
    }

    [Fact]
    public void OnPlotFinishDateChange_forwards_the_edited_text_to_the_service()
    {
        var service = new RibbonStateService();
        service.SetCatalogueWriter(null);

        GanttRibbon.OnPlotFinishDateChange(null, "30-Jun-26", service);

        Assert.Equal("30-Jun-26", service.GetPlotFinishDate());
        Assert.False(service.IsPlotFinishAuto());
    }

    [Fact]
    public void Plot_date_getters_answer_from_the_snapshot()
    {
        var adapter = new Mock<IExcelApplicationAdapter>();
        _ = adapter.Setup(a => a.HasActiveWorkbook()).Returns(true);
        var tableReader = new Mock<IGanttTableReader>();
        _ = tableReader.Setup(t => t.Read(It.IsAny<GanttChartRef?>())).Returns(GanttTableReadOutcome.Ok([]));
        var service = new RibbonStateService();
        service.SetApplicationAdapter(adapter.Object);
        service.SetTableReader(tableReader.Object);
        service.SetCatalogueWriter(null);
        service.SetPlotStartDate("15-Mar-26");
        service.SetPlotFinishDate("30-Jun-26");
        service.Refresh();

        var control = new Mock<IRibbonControl>();

        Assert.Equal("15-Mar-26", GanttRibbon.GetPlotStartDate(control.Object, service));
        Assert.Equal("30-Jun-26", GanttRibbon.GetPlotFinishDate(control.Object, service));

        // Explicit on both ends: the edit boxes must be enabled, and the
        // AUTO checkboxes unchecked.
        Assert.True(GanttRibbon.GetPlotStartDateEnabled(control.Object, service));
        Assert.True(GanttRibbon.GetPlotFinishDateEnabled(control.Object, service));
        Assert.False(GanttRibbon.GetPlotStartAuto(control.Object, service));
        Assert.False(GanttRibbon.GetPlotFinishAuto(control.Object, service));
    }

    [Fact]
    public void Plot_date_getters_disable_the_edit_box_while_auto_is_on()
    {
        var service = new RibbonStateService();

        var control = new Mock<IRibbonControl>();

        Assert.False(GanttRibbon.GetPlotStartDateEnabled(control.Object, service));
        Assert.False(GanttRibbon.GetPlotFinishDateEnabled(control.Object, service));
        Assert.True(GanttRibbon.GetPlotStartAuto(control.Object, service));
        Assert.True(GanttRibbon.GetPlotFinishAuto(control.Object, service));
    }

    [Fact]
    public void Plot_date_getText_degrades_to_empty_when_the_snapshot_probe_fails()
    {
        // Fail-open is the contract: a getter that throws into Excel's
        // dispatch breaks the whole ribbon, so every plot getter degrades to
        // the safe direction — empty text, AUTO checked (the initial state),
        // and the edit box enabled rather than permanently grey.
        var broken = new ThrowingStateService();
        var control = new Mock<IRibbonControl>();

        Assert.Equal(string.Empty, GanttRibbon.GetPlotStartDate(control.Object, broken));
        Assert.Equal(string.Empty, GanttRibbon.GetPlotFinishDate(control.Object, broken));
        Assert.True(GanttRibbon.GetPlotStartAuto(control.Object, broken));
        Assert.True(GanttRibbon.GetPlotFinishAuto(control.Object, broken));
        Assert.True(GanttRibbon.GetPlotStartDateEnabled(control.Object, broken));
        Assert.True(GanttRibbon.GetPlotFinishDateEnabled(control.Object, broken));
    }

    private sealed class ThrowingStateService : RibbonStateService
    {
        internal override string GetPlotStartDate() => throw new InvalidOperationException("probe failed");

        internal override string GetPlotFinishDate() => throw new InvalidOperationException("probe failed");

        internal override bool IsPlotStartAuto() => throw new InvalidOperationException("probe failed");

        internal override bool IsPlotFinishAuto() => throw new InvalidOperationException("probe failed");

        internal override bool GetEnabled(string? controlId) => true;
    }

    /// <summary>Null dependencies are refused at the boundary, not at first use.</summary>
    [Fact]
    public void OnPlotStartAutoClick_throws_for_a_null_state_service()
    {
        var control = new Mock<IRibbonControl>();

        Assert.Throws<ArgumentNullException>(
            () => GanttRibbon.OnPlotStartAutoClick(control.Object, true, null!));
    }

    /// <summary>Null dependencies are refused at the boundary, not at first use.</summary>
    [Fact]
    public void OnPlotFinishAutoClick_throws_for_a_null_state_service()
    {
        var control = new Mock<IRibbonControl>();

        Assert.Throws<ArgumentNullException>(
            () => GanttRibbon.OnPlotFinishAutoClick(control.Object, true, null!));
    }

    /// <summary>
    /// The checkbox honours Excel's pressed state (fix plan ruling 2): checking
    /// AUTO enters automatic mode, unchecking arms explicit mode.
    /// </summary>
    [Fact]
    public void OnPlotStartAutoClick_honours_the_pressed_state_Excel_reports()
    {
        var control = new Mock<IRibbonControl>();

        var autoService = new RibbonStateService();
        autoService.SetCatalogueWriter(null);
        GanttRibbon.OnPlotStartAutoClick(control.Object, true, autoService);
        Assert.True(autoService.IsPlotStartAuto());

        var explicitService = new RibbonStateService();
        explicitService.SetCatalogueWriter(null);
        explicitService.SetPlotStartDate("15-Mar-26");
        GanttRibbon.OnPlotStartAutoClick(control.Object, false, explicitService);
        Assert.False(explicitService.IsPlotStartAuto());
    }

    /// <summary>
    /// The checkbox honours Excel's pressed state (fix plan ruling 2): checking
    /// AUTO enters automatic mode, unchecking arms explicit mode.
    /// </summary>
    [Fact]
    public void OnPlotFinishAutoClick_honours_the_pressed_state_Excel_reports()
    {
        var control = new Mock<IRibbonControl>();

        var autoService = new RibbonStateService();
        autoService.SetCatalogueWriter(null);
        GanttRibbon.OnPlotFinishAutoClick(control.Object, true, autoService);
        Assert.True(autoService.IsPlotFinishAuto());

        var explicitService = new RibbonStateService();
        explicitService.SetCatalogueWriter(null);
        explicitService.SetPlotFinishDate("30-Jun-26");
        GanttRibbon.OnPlotFinishAutoClick(control.Object, false, explicitService);
        Assert.False(explicitService.IsPlotFinishAuto());
    }

    /// <summary>
    /// Positive for the uncheck fix: unchecking AUTO with a stored date
    /// persists Explicit with that date, so the next workbook load cannot
    /// revert the box to checked. The date commit's own write is not counted:
    /// only the uncheck's persist is asserted.
    /// </summary>
    [Fact]
    public void SetPlotStartAuto_uncheck_with_a_stored_date_persists_explicit()
    {
        // CommandBoundary.Instance is a process-wide singleton: save
        // its log and restore it afterwards so this test's mock does
        // not leak into other tests. SetLog(null) throws, so a null
        // original is restored by resetting the boundary to its
        // pristine state.
        var originalLog = CommandBoundary.Instance.GetLog();
        var log = new Mock<IRollingLog>();
        CommandBoundary.Instance.SetLog(log.Object);
        try
        {
            var service = new RibbonStateService();
            service.SetCatalogueWriter(null);
            service.SetPlotStartDate("15-Mar-26");
            var writer = new Mock<IConfigCatalogueWriter>(MockBehavior.Strict);
            _ = writer
                .Setup(w => w.WriteSettings(It.Is<IReadOnlyDictionary<string, string>>(
                    settings =>
                        settings["PlotStartMode"] == "Explicit"
                        && settings["PlotStartDate"] == "15-Mar-26")))
                .Returns(ConfigWriteOutcome.Ok());
            service.SetCatalogueWriter(writer.Object);

            service.SetPlotStartAuto(false);

            writer.Verify(
                w => w.WriteSettings(It.IsAny<IReadOnlyDictionary<string, string>>()),
                Times.Once);
            Assert.False(service.IsPlotStartAuto());
            Assert.Equal("15-Mar-26", service.GetPlotStartDate());
        }
        finally
        {
            if (originalLog is null)
            {
                CommandBoundary.Reset();
            }
            else
            {
                CommandBoundary.Instance.SetLog(originalLog);
            }
        }
    }

    /// <summary>
    /// Positive for the uncheck fix on the finish end: unchecking AUTO with a
    /// stored date persists Explicit with that date. The date commit's own
    /// write is not counted: only the uncheck's persist is asserted.
    /// </summary>
    [Fact]
    public void SetPlotFinishAuto_uncheck_with_a_stored_date_persists_explicit()
    {
        // CommandBoundary.Instance is a process-wide singleton: save
        // its log and restore it afterwards so this test's mock does
        // not leak into other tests. SetLog(null) throws, so a null
        // original is restored by resetting the boundary to its
        // pristine state.
        var originalLog = CommandBoundary.Instance.GetLog();
        var log = new Mock<IRollingLog>();
        CommandBoundary.Instance.SetLog(log.Object);
        try
        {
            var service = new RibbonStateService();
            service.SetCatalogueWriter(null);
            service.SetPlotFinishDate("30-Jun-26");
            var writer = new Mock<IConfigCatalogueWriter>(MockBehavior.Strict);
            _ = writer
                .Setup(w => w.WriteSettings(It.Is<IReadOnlyDictionary<string, string>>(
                    settings =>
                        settings["PlotFinishMode"] == "Explicit"
                        && settings["PlotFinishDate"] == "30-Jun-26")))
                .Returns(ConfigWriteOutcome.Ok());
            service.SetCatalogueWriter(writer.Object);

            service.SetPlotFinishAuto(false);

            writer.Verify(
                w => w.WriteSettings(It.IsAny<IReadOnlyDictionary<string, string>>()),
                Times.Once);
            Assert.False(service.IsPlotFinishAuto());
            Assert.Equal("30-Jun-26", service.GetPlotFinishDate());
        }
        finally
        {
            if (originalLog is null)
            {
                CommandBoundary.Reset();
            }
            else
            {
                CommandBoundary.Instance.SetLog(originalLog);
            }
        }
    }

    /// <summary>Null dependencies are refused at the boundary, not at first use.</summary>
    [Fact]
    public void OnPlotStartDateChange_throws_for_a_null_state_service()
    {
        var control = new Mock<IRibbonControl>();

        Assert.Throws<ArgumentNullException>(
            () => GanttRibbon.OnPlotStartDateChange(control.Object, "15-Mar-26", null!));
    }

    /// <summary>Null dependencies are refused at the boundary, not at first use.</summary>
    [Fact]
    public void OnPlotFinishDateChange_throws_for_a_null_state_service()
    {
        var control = new Mock<IRibbonControl>();

        Assert.Throws<ArgumentNullException>(
            () => GanttRibbon.OnPlotFinishDateChange(control.Object, "30-Jun-26", null!));
    }

    /// <summary>
    /// Null dependencies are refused at the boundary, not at first use.
    /// </summary>
    [Fact]
    public void GetPlotStartDate_throws_for_a_null_state_service()
    {
        var control = new Mock<IRibbonControl>();

        Assert.Throws<ArgumentNullException>(
            () => GanttRibbon.GetPlotStartDate(control.Object, null!));
    }
}
