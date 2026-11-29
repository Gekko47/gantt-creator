using GanttCreator.Core;
using GanttCreator.Office;
using Moq;
using Excel = Microsoft.Office.Interop.Excel;

namespace GanttCreator.Office.ContractTests;

/// <summary>
/// The native-copy identity repair's refusals and its empty case (ADR-0078 D9). The COM writes are
/// covered by the R11.3a probe's facts and the duplicator's adapter tests; these facts pin the
/// decisions the repair makes before it touches anything.
/// </summary>
public sealed class ExcelGanttChartIdentityRepairerTests
{
    [Fact]
    public void Repair_refuses_without_an_application()
    {
        GanttChartIdentityRepairOutcome outcome =
            new ExcelGanttChartIdentityRepairer(null).Repair();

        Assert.Equal(GanttChartIdentityRepairRefusal.NoActiveWorkbook, outcome.Refusal);
        Assert.Equal(0, outcome.RepairedCount);
    }

    [Fact]
    public void Repair_refuses_when_the_guard_sees_no_workbook()
    {
        var guard = new Mock<IWorksheetProtectionGuard>();
        _ = guard.Setup(g => g.Query()).Returns(ProtectionGuardOutcome.NoActiveWorkbook);

        GanttChartIdentityRepairOutcome outcome =
            new ExcelGanttChartIdentityRepairer(null, protectionGuard: guard.Object).Repair();

        Assert.Equal(GanttChartIdentityRepairRefusal.NoActiveWorkbook, outcome.Refusal);
    }

    /// <summary>
    /// A healthy workbook is untouched: no copy means no write, and the count says so.
    /// </summary>
    [Fact]
    public void Repair_does_nothing_when_no_identity_is_shared()
    {
        var guard = new Mock<IWorksheetProtectionGuard>();
        _ = guard.Setup(g => g.Query()).Returns(ProtectionGuardOutcome.NotProtected);
        var locator = new Mock<IGanttChartLocator>();
        _ = locator.Setup(l => l.FindAmbiguousCopies()).Returns([]);
        var application = new Mock<Excel.Application>();
        var workbook = new Mock<Excel.Workbook>();
        _ = application.SetupGet(a => a.ActiveWorkbook).Returns(workbook.Object);

        GanttChartIdentityRepairOutcome outcome = new ExcelGanttChartIdentityRepairer(
            application.Object, locator.Object, guard.Object).Repair();

        Assert.True(outcome.Succeeded);
        Assert.Equal(0, outcome.RepairedCount);
    }

    /// <summary>
    /// A copy the locator named but the workbook no longer holds is a refusal, not a silent skip: the
    /// repair cannot prove anything about a sheet it cannot find.
    /// </summary>
    [Fact]
    public void Repair_refuses_a_copy_whose_sheet_is_gone()
    {
        var guard = new Mock<IWorksheetProtectionGuard>();
        _ = guard.Setup(g => g.Query()).Returns(ProtectionGuardOutcome.NotProtected);
        var application = new Mock<Excel.Application>();
        var workbook = new Mock<Excel.Workbook>();
        var sheets = new Mock<Excel.Sheets>();
        var locator = new Mock<IGanttChartLocator>();
        _ = application.SetupGet(a => a.ActiveWorkbook).Returns(workbook.Object);
        _ = workbook.SetupGet(w => w.Sheets).Returns(sheets.Object);
        _ = sheets.SetupGet(s => s.Count).Returns(0);
        _ = locator.Setup(l => l.FindAmbiguousCopies()).Returns(
            [new GanttChartAmbiguousCopy("Gantt (2)", "tblGanttData8", GanttChartId.New())]);

        GanttChartIdentityRepairOutcome outcome = new ExcelGanttChartIdentityRepairer(
            application.Object, locator.Object, guard.Object).Repair();

        Assert.Equal(GanttChartIdentityRepairRefusal.SheetMissing, outcome.Refusal);
    }
}
