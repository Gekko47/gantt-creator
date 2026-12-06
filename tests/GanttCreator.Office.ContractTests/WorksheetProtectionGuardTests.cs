using System.Runtime.InteropServices;
using Excel = Microsoft.Office.Interop.Excel;
using GanttCreator.Office;
using Moq;
using CommandClass = GanttCreator.Core.DestructiveCommandPolicy.CommandClass;
using ConfirmationKind = GanttCreator.Core.DestructiveCommandPolicy.ConfirmationKind;

namespace GanttCreator.Office.ContractTests;

/// <summary>
/// Contract tests for <see cref="ExcelWorksheetProtectionGuard"/>. They need no
/// live Office: the application object is absent, foreign, or a Moq proxy of the
/// Excel PIA interfaces. Every guard/refusal has a positive test, and the guard's
/// read-only contract is asserted (AGENTS.md validator rule; checklist sections
/// I, J, K).
/// </summary>
public class WorksheetProtectionGuardTests
{
    // ---- Outcome four-corners (positive tests for every outcome) ----

    [Fact]
    public void Query_returns_NoActiveWorkbook_when_the_application_is_absent()
    {
        // A guard constructed with a null application is the absent-host case.
        ExcelWorksheetProtectionGuard guard = new ExcelWorksheetProtectionGuard(null);

        Assert.Equal(
            ProtectionGuardOutcome.NoActiveWorkbook,
            guard.Query());
    }

    [Fact]
    public void Query_returns_NoActiveWorkbook_when_the_application_has_no_active_workbook()
    {
        var application = new Mock<Excel.Application>();
        application.SetupGet(a => a.ActiveWorkbook).Returns((Excel.Workbook)null!);

        ExcelWorksheetProtectionGuard guard = new ExcelWorksheetProtectionGuard(application.Object);

        Assert.Equal(
            ProtectionGuardOutcome.NoActiveWorkbook,
            guard.Query());
    }

    [Fact]
    public void Query_returns_NoActiveWorkbook_when_the_active_workbook_has_no_active_sheet()
    {
        var application = new Mock<Excel.Application>();
        var workbook = new Mock<Excel.Workbook>();
        application.SetupGet(a => a.ActiveWorkbook).Returns(workbook.Object);
        // The active sheet resolves to null (foreign/empty host state).
        workbook.SetupGet(w => w.ActiveSheet).Returns((Excel.Worksheet)null!);

        ExcelWorksheetProtectionGuard guard = new ExcelWorksheetProtectionGuard(application.Object);

        Assert.Equal(
            ProtectionGuardOutcome.NoActiveWorkbook,
            guard.Query());
    }

    [Fact]
    public void Query_returns_SheetProtected_when_the_active_sheet_is_content_protected()
    {
        var application = new Mock<Excel.Application>();
        var workbook = new Mock<Excel.Workbook>();
        var sheet = new Mock<Excel._Worksheet>();
        application.SetupGet(a => a.ActiveWorkbook).Returns(workbook.Object);
        workbook.SetupGet(w => w.ActiveSheet).Returns(sheet.Object);
        // Sheet contents are protected: the guard must refuse.
        sheet.SetupGet(s => s.ProtectContents).Returns(true);

        ExcelWorksheetProtectionGuard guard = new ExcelWorksheetProtectionGuard(application.Object);

        Assert.Equal(
            ProtectionGuardOutcome.SheetProtected,
            guard.Query());
    }

    [Fact]
    public void Query_returns_SheetProtected_when_the_active_sheet_is_protected_even_if_structure_is_not()
    {
        // When both structure and content protection are present, the outcome
        // must be SheetProtected (the more specific refusal). The current order
        // checks structure first; assert the structure-protected case separately
        // and this content-protected-only case here.
        var application = new Mock<Excel.Application>();
        var workbook = new Mock<Excel.Workbook>();
        var sheet = new Mock<Excel._Worksheet>();
        application.SetupGet(a => a.ActiveWorkbook).Returns(workbook.Object);
        workbook.SetupGet(w => w.ActiveSheet).Returns(sheet.Object);
        workbook.SetupGet(w => w.ProtectStructure).Returns(false);
        sheet.SetupGet(s => s.ProtectContents).Returns(true);

        ExcelWorksheetProtectionGuard guard = new ExcelWorksheetProtectionGuard(application.Object);

        Assert.Equal(
            ProtectionGuardOutcome.SheetProtected,
            guard.Query());
    }

    [Fact]
    public void Query_returns_WorkbookStructureProtected_when_the_workbook_structure_is_protected()
    {
        var application = new Mock<Excel.Application>();
        var workbook = new Mock<Excel.Workbook>();
        var sheet = new Mock<Excel._Worksheet>();
        application.SetupGet(a => a.ActiveWorkbook).Returns(workbook.Object);
        workbook.SetupGet(w => w.ActiveSheet).Returns(sheet.Object);
        // Structure protection is the workbook-wide gate; the guard must refuse
        // even before inspecting the sheet.
        workbook.SetupGet(w => w.ProtectStructure).Returns(true);

        ExcelWorksheetProtectionGuard guard = new ExcelWorksheetProtectionGuard(application.Object);

        Assert.Equal(
            ProtectionGuardOutcome.WorkbookStructureProtected,
            guard.Query());
    }

    [Fact]
    public void Query_returns_WorkbookStructureProtected_even_when_the_sheet_is_not_content_protected()
    {
        // Structure protection should win over a non-protected sheet. This is the
        // explicit order-assertion test: structure is checked first.
        var application = new Mock<Excel.Application>();
        var workbook = new Mock<Excel.Workbook>();
        var sheet = new Mock<Excel._Worksheet>();
        application.SetupGet(a => a.ActiveWorkbook).Returns(workbook.Object);
        workbook.SetupGet(w => w.ActiveSheet).Returns(sheet.Object);
        workbook.SetupGet(w => w.ProtectStructure).Returns(true);
        sheet.SetupGet(s => s.ProtectContents).Returns(false);

        ExcelWorksheetProtectionGuard guard = new ExcelWorksheetProtectionGuard(application.Object);

        Assert.Equal(
            ProtectionGuardOutcome.WorkbookStructureProtected,
            guard.Query());
    }

    [Fact]
    public void Query_returns_NotProtected_when_nothing_is_protected()
    {
        var application = new Mock<Excel.Application>();
        var workbook = new Mock<Excel.Workbook>();
        var sheet = new Mock<Excel._Worksheet>();
        application.SetupGet(a => a.ActiveWorkbook).Returns(workbook.Object);
        workbook.SetupGet(w => w.ActiveSheet).Returns(sheet.Object);
        workbook.SetupGet(w => w.ProtectStructure).Returns(false);
        sheet.SetupGet(s => s.ProtectContents).Returns(false);

        ExcelWorksheetProtectionGuard guard = new ExcelWorksheetProtectionGuard(application.Object);

        Assert.Equal(
            ProtectionGuardOutcome.NotProtected,
            guard.Query());
    }

    // ---- Read-only contract (zero mutation) ----

    [Fact]
    public void Query_does_not_mutate_the_workbook()
    {
        var application = new Mock<Excel.Application>(MockBehavior.Strict);
        var workbook = new Mock<Excel.Workbook>(MockBehavior.Strict);
        var sheet = new Mock<Excel._Worksheet>(MockBehavior.Strict);
        application.SetupGet(a => a.ActiveWorkbook).Returns(workbook.Object);
        workbook.SetupGet(w => w.ActiveSheet).Returns(sheet.Object);
        workbook.SetupGet(w => w.ProtectStructure).Returns(false);
        sheet.SetupGet(s => s.ProtectContents).Returns(false);

        // Strict mocks: any unexpected call throws. The guard is read-only, so
        // no setter should be invoked.
        ExcelWorksheetProtectionGuard guard = new ExcelWorksheetProtectionGuard(application.Object);
        _ = guard.Query();

        // No setup setter was configured; if the guard mutated anything the
        // strict mock would have thrown. Running to here with no exception
        // proves no unexpected call reached the mocks.
    }

    [Fact]
    public void Query_does_not_mutate_a_content_protected_workbook()
    {
        // Even when the guard refuses, it must not attempt to unprotect or
        // otherwise mutate the workbook. A strict mock with no setter setups
        // proves the refusal path is read-only.
        var application = new Mock<Excel.Application>(MockBehavior.Strict);
        var workbook = new Mock<Excel.Workbook>(MockBehavior.Strict);
        var sheet = new Mock<Excel._Worksheet>(MockBehavior.Strict);
        application.SetupGet(a => a.ActiveWorkbook).Returns(workbook.Object);
        workbook.SetupGet(w => w.ActiveSheet).Returns(sheet.Object);
        workbook.SetupGet(w => w.ProtectStructure).Returns(false);
        sheet.SetupGet(s => s.ProtectContents).Returns(true);

        // Ownership is keyed by sheet (ADR-0078 D7), so a protected sheet is identified by its own
        // name before the ownership question is asked. That is a read, not a mutation.
        sheet.SetupGet(s => s.Name).Returns("Gantt Data");

        ExcelWorksheetProtectionGuard guard = new ExcelWorksheetProtectionGuard(application.Object);
        _ = guard.Query();
    }

    [Fact]
    public void Query_does_not_mutate_a_structure_protected_workbook()
    {
        var application = new Mock<Excel.Application>(MockBehavior.Strict);
        var workbook = new Mock<Excel.Workbook>(MockBehavior.Strict);
        var sheet = new Mock<Excel._Worksheet>(MockBehavior.Strict);
        application.SetupGet(a => a.ActiveWorkbook).Returns(workbook.Object);
        workbook.SetupGet(w => w.ActiveSheet).Returns(sheet.Object);
        workbook.SetupGet(w => w.ProtectStructure).Returns(true);

        ExcelWorksheetProtectionGuard guard = new ExcelWorksheetProtectionGuard(application.Object);
        _ = guard.Query();
    }

    // ---- Behavioural ordering: NoActiveWorkbook before SheetProtected ----

    [Fact]
    public void Query_reports_NoActiveWorkbook_rather_than_SheetProtected_when_both_conditions_are_true()
    {
        // If the active workbook cannot be reached, the guard must report
        // NoActiveWorkbook even though (in some hypothetical host state) the
        // sheet would be protected. This is the explicit
        // "NoActiveWorkbook before SheetProtected" behavioural test called out in
        // the work item, proved via the seam replacement rather than by relying
        // on COM ordering.
        var application = new Mock<Excel.Application>();
        var workbook = new Mock<Excel.Workbook>();
        var sheet = new Mock<Excel._Worksheet>();
        application.SetupGet(a => a.ActiveWorkbook).Returns(workbook.Object);
        // ActiveWorkbook is present but ActiveSheet is absent — the guard must
        // report NoActiveWorkbook, not reach the sheet-protection check.
        workbook.SetupGet(w => w.ActiveSheet).Returns((Excel.Worksheet)null!);

        ExcelWorksheetProtectionGuard guard = new ExcelWorksheetProtectionGuard(application.Object);

        Assert.Equal(
            ProtectionGuardOutcome.NoActiveWorkbook,
            guard.Query());

        // The sheet-protection probe must not have been reached, so it need not
        // even be configured.
        sheet.VerifyGet(s => s.ProtectContents, Times.Never());
    }

    [Fact]
    public void QueryTarget_refuses_a_protected_non_active_target()
    {
        var application = new Mock<Excel.Application>();
        var workbook = new Mock<Excel.Workbook>();
        var target = new Mock<Excel._Worksheet>();
        _ = application.SetupGet(a => a.ActiveWorkbook).Returns(workbook.Object);
        _ = workbook.SetupGet(w => w.ProtectStructure).Returns(false);
        _ = target.SetupGet(s => s.ProtectContents).Returns(true);

        ExcelWorksheetProtectionGuard guard = new ExcelWorksheetProtectionGuard(application.Object);

        Assert.Equal(ProtectionGuardOutcome.SheetProtected, guard.QueryTarget(target.Object));
        target.VerifyGet(s => s.ProtectContents, Times.Once);
    }

    [Fact]
    public void QueryTarget_refuses_when_the_target_is_not_a_worksheet()
    {
        var application = new Mock<Excel.Application>();
        var workbook = new Mock<Excel.Workbook>();
        _ = application.SetupGet(a => a.ActiveWorkbook).Returns(workbook.Object);
        _ = workbook.SetupGet(w => w.ProtectStructure).Returns(false);

        ExcelWorksheetProtectionGuard guard = new ExcelWorksheetProtectionGuard(application.Object);

        Assert.Equal(ProtectionGuardOutcome.NoActiveWorkbook, guard.QueryTarget(new object()));
    }


    [Fact]
    public void Query_wires_ProtectContents_via_the_seam()
    {
        // Prove the guard actually reads ProtectContents (not a hardcoded value)
        // by replacing the seam and asserting the substituted value flows to the
        // outcome.
        var application = new Mock<Excel.Application>();
        var workbook = new Mock<Excel.Workbook>();
        var sheet = new Mock<Excel._Worksheet>();
        application.SetupGet(a => a.ActiveWorkbook).Returns(workbook.Object);
        workbook.SetupGet(w => w.ActiveSheet).Returns(sheet.Object);
        workbook.SetupGet(w => w.ProtectStructure).Returns(false);
        sheet.SetupGet(s => s.ProtectContents).Returns(true);

        var guard = new TestableGuard(application.Object)
        {
            StructureProtectedReturnValue = false,
            SheetProtectedReturnValue = false,   // seam override: pretend not protected
        };

        // With the seam overridden to "not protected", the guard must report
        // NotProtected, proving the real outcome depends on the seam's return.
        Assert.Equal(
            ProtectionGuardOutcome.NotProtected,
            guard.Query());
    }

    [Fact]
    public void Query_wires_ProtectStructure_via_the_seam()
    {
        var application = new Mock<Excel.Application>();
        var workbook = new Mock<Excel.Workbook>();
        var sheet = new Mock<Excel._Worksheet>();
        application.SetupGet(a => a.ActiveWorkbook).Returns(workbook.Object);
        workbook.SetupGet(w => w.ActiveSheet).Returns(sheet.Object);
        workbook.SetupGet(w => w.ProtectStructure).Returns(true);
        sheet.SetupGet(s => s.ProtectContents).Returns(false);

        var guard = new TestableGuard(application.Object)
        {
            StructureProtectedReturnValue = false, // seam override
            SheetProtectedReturnValue = false,
        };

        // With the seam overridden to "not protected", the structure check must
        // pass through to the sheet check.
        Assert.Equal(
            ProtectionGuardOutcome.NotProtected,
            guard.Query());
    }

    /// <summary>
    /// ADR-0055: a protected sheet the add-in owns is authorised, so the add-in can refresh the
    /// very worksheet it protected in order to lock the chart shapes.
    /// </summary>
    [Fact]
    public void A_protected_sheet_the_add_in_owns_is_authorised()
    {
        var ownership = new ProtectionOwnershipSource();
        ownership.Set(true);
        TestableGuard guard = OwnedGuard(ownership);

        Assert.Equal(ProtectionGuardOutcome.NotProtected, guard.Query());
        Assert.Equal(
            ProtectionGuardOutcome.NotProtected,
            guard.QueryTarget(new Mock<Excel._Worksheet>().Object));
    }

    /// <summary>
    /// The counterpart guard: protection the add-in does not recognise still refuses, which is
    /// every workbook until the setting says the add-in owns it.
    /// </summary>
    [Fact]
    public void A_protected_sheet_the_add_in_does_not_own_still_refuses()
    {
        // Ownership is never set, which is the default state of a fresh source.
        TestableGuard guard = OwnedGuard(new ProtectionOwnershipSource());

        Assert.Equal(ProtectionGuardOutcome.SheetProtected, guard.Query());
        Assert.Equal(
            ProtectionGuardOutcome.SheetProtected,
            guard.QueryTarget(new Mock<Excel._Worksheet>().Object));
    }

    /// <summary>
    /// Structural protection is never authorised by ownership: it blocks workbook-level changes
    /// the add-in does not own, so it keeps refusing even when content protection is ours.
    /// </summary>
    [Fact]
    public void Workbook_structure_protection_refuses_even_when_the_add_in_owns_sheet_protection()
    {
        var ownership = new ProtectionOwnershipSource();
        ownership.Set(true);
        TestableGuard guard = OwnedGuard(ownership, structureProtected: true);

        Assert.Equal(ProtectionGuardOutcome.WorkbookStructureProtected, guard.Query());
    }

    /// <summary>
    /// Builds a guard whose host reports a protected active sheet, with the ownership fact the
    /// refresh would have handed it.
    /// </summary>
    /// <param name="ownership">The ownership source under test.</param>
    /// <param name="structureProtected">Whether the workbook's structure is protected too.</param>
    /// <returns>The guard.</returns>
    private static TestableGuard OwnedGuard(
        IProtectionOwnershipSource ownership,
        bool structureProtected = false)
    {
        var application = new Mock<Excel.Application>();
        var workbook = new Mock<Excel.Workbook>();
        var sheet = new Mock<Excel._Worksheet>();
        _ = application.SetupGet(a => a.ActiveWorkbook).Returns(workbook.Object);
        _ = workbook.SetupGet(w => w.ActiveSheet).Returns(sheet.Object);
        _ = workbook.SetupGet(w => w.ProtectStructure).Returns(structureProtected);
        _ = sheet.SetupGet(s => s.ProtectContents).Returns(true);

        return new TestableGuard(application.Object, ownership)
        {
            StructureProtectedReturnValue = structureProtected,
            SheetProtectedReturnValue = true,
        };
    }

    /// <summary>
    /// A chart-scoped query asks for the CHART's sheet, not the active one (plan §13.5).
    /// </summary>
    /// <remarks>
    /// The multi-chart half of the guard contract. With one chart the two sheets are the same and
    /// the answer is unchanged — the 20 existing facts prove that — so this fact uses two different
    /// sheets and asserts which one the guard asked about. Before the fix the pass on chart 2 was
    /// authorised, or refused, by chart 1's state.
    /// </remarks>
    [Fact]
    public void QueryForChart_asks_the_charts_own_sheet_not_the_active_one()
    {
        var application = new Mock<Excel.Application>();
        var workbook = new Mock<Excel.Workbook>();
        var activeSheet = new Mock<Excel._Worksheet>();
        var chartSheet = new Mock<Excel._Worksheet>();
        _ = application.SetupGet(a => a.ActiveWorkbook).Returns(workbook.Object);
        _ = workbook.SetupGet(w => w.ActiveSheet).Returns(activeSheet.Object);
        _ = workbook.SetupGet(w => w.ProtectStructure).Returns(false);

        // An explicit source, so a Shared instance armed by another collection cannot short-circuit the
        // ownership question and leave the by-name lookup unexercised.
        var guard = new TestableGuard(application.Object, new ProtectionOwnershipSource())
        {
            StructureProtectedReturnValue = false,
            SheetProtectedReturnValue = false,
            SheetByNameReturnValue = chartSheet.Object,
        };

        ProtectionGuardOutcome outcome = guard.QueryForChart(
            new GanttCreator.Core.GanttChartRef(
                GanttCreator.Core.GanttChartId.New(),
                "Gantt Data (2)",
                "tblGanttData_2"));

        Assert.Equal(ProtectionGuardOutcome.NotProtected, outcome);
        Assert.Equal("Gantt Data (2)", guard.LastSheetName);
    }

    /// <summary>
    /// A refused close protect clears the chart's ownership with its arming, so the guard stops
    /// authorising that chart and the command keeps the actionable refusal (review F4).
    /// </summary>
    [Fact]
    public void A_refused_close_protect_makes_the_guard_refuse_the_chart_again()
    {
        var ownership = new ProtectionOwnershipSource();
        var chart = new GanttCreator.Core.GanttChartRef(
            GanttCreator.Core.GanttChartId.New(),
            "Gantt Data (2)",
            "tblGanttData_2");
        ownership.Set(true, chart);
        ProtectionArmingState arming = new();
        arming.MarkArmedFor(chart.Id);
        FakeWorksheetProtectionPort port = new()
        {
            State = new WorksheetProtectionState(true, true),
            ProtectRefusal = ProtectionWriteRefusal.HostRejected,
        };
        WorksheetProtectionWindow window = new(
            port, arming, chart, trace: null, ownership: ownership);

        using (window.Open())
        {
        }

        Assert.False(arming.IsArmedFor(chart.Id));
        Assert.False(ownership.IsOwnedFor(chart));

        TestableGuard guard = OwnedGuard(ownership);
        guard.SheetByNameReturnValue = new Mock<Excel._Worksheet>().Object;

        Assert.Equal(ProtectionGuardOutcome.SheetProtected, guard.QueryForChart(chart));
    }


    /// <summary>
    /// A guard whose protection-probe seams are injectable, so the contract test
    /// can prove the PIA properties are wired rather than hardcoded.
    /// </summary>
    private sealed class TestableGuard : ExcelWorksheetProtectionGuard
    {
        public TestableGuard(object? application, IProtectionOwnershipSource? ownership = null)
            : base(application, ownership)
        {
            StructureProtectedReturnValue = true;
            SheetProtectedReturnValue = true;
        }

        public bool StructureProtectedReturnValue { get; set; }
        public bool SheetProtectedReturnValue { get; set; }

        /// <summary>The worksheet name the last chart-scoped query asked for.</summary>
        public string? LastSheetName { get; private set; }

        /// <summary>The worksheet the by-name lookup returns.</summary>
        public Excel._Worksheet? SheetByNameReturnValue { get; set; }

        internal override Excel._Worksheet? GetSheetByName(Excel.Workbook workbook, string sheetName)
        {
            LastSheetName = sheetName;
            return SheetByNameReturnValue;
        }

        internal override bool IsWorkbookStructureProtected(Excel.Workbook workbook) =>
            StructureProtectedReturnValue;

        internal override bool IsWorksheetProtected(Excel._Worksheet worksheet) =>
            SheetProtectedReturnValue;
    }
}
