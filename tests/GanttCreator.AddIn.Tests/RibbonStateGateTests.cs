
using ExcelDna.Integration.CustomUI;
using GanttCreator.Office;
using Moq;
using static GanttCreator.AddIn.Tests.RibbonStateTestSupport;

namespace GanttCreator.AddIn.Tests;

/// <summary>
/// The gate half of <see cref="RibbonStateService"/>: which groups a mode hides, and which controls
/// <c>GetEnabled</c> reports — the workbook, log and initialised facts, the critical-interval rule,
/// and the fail-open answers for ids the service does not know.
/// </summary>
/// <remarks>
/// Shares the <c>diagnostics-service</c> collection: these facts arm the same session singleton the
/// host-lifecycle facts arm and reset, so xUnit runs the collection's classes sequentially. The
/// constructor and <see cref="Dispose"/> reset it around every fact.
/// </remarks>
[Collection("diagnostics-service")]
public sealed class RibbonStateGateTests : IDisposable
{
    public RibbonStateGateTests() => RibbonStateService.Reset();

    public void Dispose()
    {
        RibbonStateService.Reset();
        GC.SuppressFinalize(this);
    }
    [Fact]
    public void GetVisible_hides_a_group_it_does_not_know()
    {
        var service = Arm(new TestExcelApplicationAdapter { ActiveWorkbook = true });

        Assert.False(service.GetVisible("grpUnknown"));
        Assert.False(service.GetVisible(null));
    }
    [Fact]
    public void Critical_interval_is_enabled_when_the_table_has_an_eligible_parent()
    {
        var service = ArmedWithTableRead(
            new TestExcelApplicationAdapter { ActiveWorkbook = true },
            GanttTableReadOutcome.Ok([Row(1, "As-Planned Activity")]));

        Assert.True(service.GetEnabled(RibbonControlIds.CriticalIntervalMenuItem));
    }

    [Fact]
    public void Critical_interval_is_disabled_when_no_row_can_own_it()
    {
        // Positive test for the gate: a table of leaves and structural rows has
        // no parent, so the item is disabled rather than raising an error after
        // the click. This is the "refuse only when none exists" rule.
        var service = ArmedWithTableRead(
            new TestExcelApplicationAdapter { ActiveWorkbook = true },
            GanttTableReadOutcome.Ok(
            [
                Row(1, "As-Planned Milestone"),
                Row(2, "Spacer"),
                Row(3, "Splitter"),
            ]));

        Assert.False(service.GetEnabled(RibbonControlIds.CriticalIntervalMenuItem));
    }

    [Fact]
    public void Critical_interval_is_disabled_when_the_table_is_empty()
    {
        var service = ArmedWithTableRead(
            new TestExcelApplicationAdapter { ActiveWorkbook = true },
            GanttTableReadOutcome.Ok([]));

        Assert.False(service.GetEnabled(RibbonControlIds.CriticalIntervalMenuItem));
    }

    /// <summary>
    /// R11.3e: Duplicate chart is a chart command, so it carries the Export group's Ready +
    /// active-Gantt-sheet gate rather than the looser workbook-presence one.
    /// </summary>
    [Fact]
    public void The_duration_controls_gate_on_an_initialised_gantt_sheet()
    {
        // R5.25: the split button, its rows and the settings row are chart commands, so
        // they share the Chart group's gate. The container is named in the truth table as
        // well, so the arrow cannot stay live beside a disabled primary.
        var unarmed = new RibbonStateService();
        Assert.False(unarmed.GetEnabled(RibbonControlIds.DurationModeSplit));
        Assert.False(unarmed.GetEnabled(RibbonControlIds.WorkdaySettings));

        var service = ArmedWithTableRead(
            new TestExcelApplicationAdapter { ActiveWorkbook = true },
            GanttTableReadOutcome.Ok([Row(1, "As-Planned Activity")]));

        Assert.True(service.GetEnabled(RibbonControlIds.DurationModeSplit));
        Assert.True(service.GetEnabled(RibbonControlIds.DurationModePrimary));
        Assert.True(service.GetEnabled(RibbonControlIds.DurationModeCalendar));
        Assert.True(service.GetEnabled(RibbonControlIds.DurationModeWorking));
        Assert.True(service.GetEnabled(RibbonControlIds.WorkdaySettings));
    }

    /// <summary>
    /// R5.27 increment 3 (owner instruction 2026-12-08): the date splits are reverted, so
    /// the two Auto boxes are siblings again and stay live while checked, while only the
    /// pickers grey out. This is the pre-increment-2 truth table restored exactly.
    /// </summary>
    /// <remarks>
    /// Successor to `The_date_splits_stay_enabled_while_auto_is_checked`, and stronger: it
    /// pins the surviving Auto/picker state pair AND the absence of both split containers,
    /// so a re-split that keeps the old gate arm still fails here.
    /// </remarks>
    [Fact]
    public void The_date_picker_is_disabled_while_auto_is_checked_and_the_auto_box_stays_live()
    {
        // The no-chart state: Auto is disabled with everything else (it is on the shared
        // chart arm), and the picker is disabled too. The old split arm is gone, so an
        // armless id now fails open only if it is still declared in the XML.
        var unarmed = new RibbonStateService();
        Assert.False(unarmed.GetEnabled(RibbonControlIds.PlotStartAuto));
        Assert.False(unarmed.GetEnabled(RibbonControlIds.PlotFinishAuto));
        Assert.False(unarmed.GetEnabled(RibbonControlIds.PlotStartCalendar));
        Assert.False(unarmed.GetEnabled(RibbonControlIds.PlotFinishCalendar));

        RibbonStateService service = ArmedWithTableRead(
            new TestExcelApplicationAdapter { ActiveWorkbook = true },
            GanttTableReadOutcome.Ok([Row(1, "As-Planned Activity")], configurationPresent: true));
        service.SetCatalogueWriter(null);
        try
        {
            // The fresh snapshot answers AUTO on both ends: the Auto boxes are live on the
            // ribbon face and the pickers are disabled because they would duplicate it.
            Assert.True(service.GetEnabled(RibbonControlIds.PlotStartAuto));
            Assert.False(service.GetEnabled(RibbonControlIds.PlotStartCalendar));
            Assert.True(service.GetEnabled(RibbonControlIds.PlotFinishAuto));
            Assert.False(service.GetEnabled(RibbonControlIds.PlotFinishCalendar));
        }
        finally
        {
            RibbonStateService.Reset();
        }

        // The containers themselves must stay retired. They are gone from
        // RibbonControlIds, so this reads the shipped document rather than a constant.
        System.Xml.Linq.XDocument doc = System.Xml.Linq.XDocument.Parse(
            new GanttRibbon().GetCustomUI("Microsoft.Excel.Workbook"));
        Assert.DoesNotContain(
            doc.Descendants(),
            element => (string?)element.Attribute("id") is "spbPlotStart" or "spbPlotFinish");
    }

    [Fact]
    public void Duplicate_chart_is_enabled_on_a_ready_workbook_on_the_gantt_sheet()
    {
        // Ready needs a readable table AND a present configuration; the configuration is
        // explicit here for the same reason the Export-group pins state it.
        var service = ArmedWithTableRead(
            new TestExcelApplicationAdapter { ActiveWorkbook = true },
            GanttTableReadOutcome.Ok([Row(1, "As-Planned Activity")], configurationPresent: true));

        Assert.True(service.GetEnabled(RibbonControlIds.DuplicateChart));
    }

    /// <summary>
    /// The negative half: on a workbook with no configuration and no readable table the
    /// command would refuse at the configuration read, so the button is greyed rather than
    /// offered.
    /// </summary>
    [Fact]
    public void Duplicate_chart_is_disabled_when_the_workbook_is_not_ready()
    {
        var service = Arm(new TestExcelApplicationAdapter { ActiveWorkbook = true });

        Assert.False(service.GetEnabled(RibbonControlIds.DuplicateChart));
    }

    /// <summary>
    /// Owner report 2026-12-02: a disabled Add primary beside a live split arrow let the entity
    /// menus open with no chart. The container ids now carry their primary's gate, and the PNG
    /// split and its target toggles carry the Export group's Ready gate.
    /// </summary>
    [Fact]
    public void Entity_and_export_split_containers_are_disabled_when_no_chart_is_ready()
    {
        var service = Arm(new TestExcelApplicationAdapter { ActiveWorkbook = true });

        Assert.False(service.GetEnabled(RibbonControlIds.AddActivitySplit));
        Assert.False(service.GetEnabled(RibbonControlIds.AddMilestoneSplit));
        Assert.False(service.GetEnabled(RibbonControlIds.AddElementsSplit));
        Assert.False(service.GetEnabled(RibbonControlIds.ExportPng));
        Assert.False(service.GetEnabled(RibbonControlIds.ExportPngSplit));
        Assert.False(service.GetEnabled(RibbonControlIds.ExportPngTargetClipboard));
        Assert.False(service.GetEnabled(RibbonControlIds.ExportPngTargetFile));
    }

    /// <summary>
    /// The other half of the same gate: on a ready chart the containers are enabled, so the fix
    /// cannot regress to a permanently disabled control.
    /// </summary>
    [Fact]
    public void Entity_and_export_split_containers_are_enabled_on_a_ready_gantt_sheet()
    {
        var service = ArmedWithTableRead(
            new TestExcelApplicationAdapter { ActiveWorkbook = true },
            GanttTableReadOutcome.Ok([Row(1, "As-Planned Activity")], configurationPresent: true));

        Assert.True(service.GetEnabled(RibbonControlIds.AddActivitySplit));
        Assert.True(service.GetEnabled(RibbonControlIds.AddMilestoneSplit));
        Assert.True(service.GetEnabled(RibbonControlIds.AddElementsSplit));
        Assert.True(service.GetEnabled(RibbonControlIds.ExportPng));
        Assert.True(service.GetEnabled(RibbonControlIds.ExportPngSplit));
        Assert.True(service.GetEnabled(RibbonControlIds.ExportPngTargetClipboard));
        Assert.True(service.GetEnabled(RibbonControlIds.ExportPngTargetFile));
    }

    /// <summary>
    /// Owner report 2026-12-02: the margin control stayed enabled with no chart because its
    /// dedicated getter read only the Custom-size fact. The getters now compose the shared chart
    /// gate, so a non-Gantt sheet disables the margin split and its primary even in Custom size.
    /// R5.27 increment 3 retargets this guard at the two gated margin controls; the preset menu
    /// rows are plain buttons with no getEnabled, so they carry no gate to assert.
    /// Step 5 retires the two edit-box getters with their controls; the guard is retargeted,
    /// not deleted, and the width readout's successor is asserted to be a seeded projection.
    /// </summary>
    [Fact]
    public void Margin_and_width_gates_are_disabled_when_the_active_sheet_is_not_the_gantt_sheet()
    {
        var service = ArmedWithTableRead(
            new TestExcelApplicationAdapter { ActiveWorkbook = true },
            GanttTableReadOutcome.Ok(
                [Row(1, "As-Planned Activity")],
                configurationPresent: true,
                activeSheetIsGanttSheet: false));
        service.SetCatalogueWriter(null);
        service.SetCustomSizeMode();
        service.SetSizeWidthCm(30.0);

        Assert.False(service.GetEnabled(RibbonControlIds.MarginSplit));
        // R5.28 increment 4 (D1): the primary no longer has a GetEnabled entry of its own;
        // the whole split and the primary both bind GetMarginEnabled, which composes this
        // shared arm. The deleted MarginSetup state arm is therefore not asserted.
        Assert.False(GanttRibbon.GetMarginEnabled(null, service));

        // The retired GetSizeWidthCmEnabled composed the same shared gate with the
        // Custom-size fact. Its successor, lblPlotWidth, is not gated at all, so the
        // guard now proves the projection answers with the seeded custom width rather
        // than merely returning a non-null string.
        Assert.Equal("W 30.00 cm", GanttRibbon.GetPlotWidthLabel(null, service));
    }

    [Fact]
    public void GetEnabled_is_deterministic_and_never_probes_the_state_source()
    {
        var adapter = new TestExcelApplicationAdapter { ActiveWorkbook = true };
        var service = Arm(adapter, () => true);

        var capturesAfterActivate = adapter.ActiveWorkbookReads;
        var diagnostics = new List<bool>();
        var openLog = new List<bool>();
        for (var i = 0; i < 10; i++)
        {
            diagnostics.Add(service.GetEnabled(RibbonControlIds.Diagnostics));
            openLog.Add(service.GetEnabled(RibbonControlIds.OpenLog));
        }

        Assert.All(diagnostics, value => Assert.True(value));
        Assert.All(openLog, value => Assert.True(value));
        Assert.Equal(capturesAfterActivate, adapter.ActiveWorkbookReads);
    }

    [Fact]
    public void GetEnabled_never_touches_the_ribbon_handle()
    {
        var adapter = new TestExcelApplicationAdapter { ActiveWorkbook = true };
        var ribbon = new Mock<IRibbonUI>();
        var service = Arm(adapter, () => true, ribbon.Object);
        var invalidationsAfterActivate = CountInvalidations(ribbon);

        _ = service.GetEnabled(RibbonControlIds.Diagnostics);
        _ = service.GetEnabled(RibbonControlIds.OpenLog);
        _ = service.GetEnabled("btnUnknown");

        Assert.Equal(invalidationsAfterActivate, CountInvalidations(ribbon));
    }

    [Fact]
    public void GetEnabled_maps_the_diagnostics_control_to_the_workbook_fact()
    {
        var adapter = new TestExcelApplicationAdapter { ActiveWorkbook = true };
        var service = Arm(adapter);

        Assert.True(service.GetEnabled(RibbonControlIds.Diagnostics));

        adapter.ActiveWorkbook = false;
        service.Refresh();

        Assert.False(service.GetEnabled(RibbonControlIds.Diagnostics));
    }

    [Fact]
    public void GetEnabled_maps_the_open_log_control_to_the_log_fact()
    {
        var adapter = new TestExcelApplicationAdapter { ActiveWorkbook = true };
        var logAvailable = true;
        var service = Arm(adapter, () => logAvailable);

        Assert.True(service.GetEnabled(RibbonControlIds.OpenLog));

        logAvailable = false;
        service.Refresh();

        Assert.False(service.GetEnabled(RibbonControlIds.OpenLog));
    }

    [Fact]
    public void GetEnabled_maps_the_initialise_sheet_control_to_the_workbook_fact()
    {
        // R2.2: the Initialise sheet button is gated on the same workbook fact
        // as Diagnostics — it only makes sense to initialise a workbook that
        // exists. Driven from the cached snapshot, never from a live probe.
        var adapter = new TestExcelApplicationAdapter { ActiveWorkbook = true };
        var service = Arm(adapter);

        Assert.True(service.GetEnabled(RibbonControlIds.InitialiseSheet));

        adapter.ActiveWorkbook = false;
        service.Refresh();

        Assert.False(service.GetEnabled(RibbonControlIds.InitialiseSheet));
    }

    [Fact]
    public void GetEnabled_initialise_sheet_starts_disabled_before_the_first_capture()
    {
        // The initial snapshot knows no facts, so every gated control —
        // including the R2.2 Initialise sheet button — starts grey. A control
        // that is enabled before the host arms the service is a regression.
        var fresh = RibbonStateService.Instance;

        Assert.False(fresh.GetEnabled(RibbonControlIds.InitialiseSheet));
    }

    [Fact]
    public void GetEnabled_maps_the_validate_control_to_the_workbook_fact()
    {
        // R2.6: Validate reads the visible table, so it is gated on the same
        // workbook fact as Initialise sheet — driven from the cached snapshot.
        var adapter = new TestExcelApplicationAdapter { ActiveWorkbook = true };
        var service = Arm(adapter);

        Assert.True(service.GetEnabled(RibbonControlIds.ValidateSheet));

        adapter.ActiveWorkbook = false;
        service.Refresh();

        Assert.False(service.GetEnabled(RibbonControlIds.ValidateSheet));
    }

    [Fact]
    public void GetEnabled_is_enabled_for_unknown_null_and_whitespace_control_ids()
    {
        var service = Arm(new TestExcelApplicationAdapter { ActiveWorkbook = false }, () => false);

        Assert.True(service.GetEnabled("btnNotRegistered"));
        Assert.True(service.GetEnabled(null));
        Assert.True(service.GetEnabled("   "));
    }
}
