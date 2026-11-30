using Excel = Microsoft.Office.Interop.Excel;
using GanttCreator.Core;
using GanttCreator.Office;
using Moq;

namespace GanttCreator.Office.ContractTests;

/// <summary>
/// Protection ownership is remembered per chart, keyed by the sheet the guard is asked about
/// (ADR-0078 D7).
/// </summary>
/// <remarks>
/// The add-in protects one worksheet per chart, but the ownership fact was a single session flag.
/// A pass on chart 1 therefore authorised a write to chart 2's protected sheet — including
/// protection the user applied — because the guard's own remark still claimed "the add-in protects
/// exactly one worksheet". These facts pin the per-sheet rule and the default-chart compatibility
/// a one-chart workbook depends on.
/// </remarks>
public sealed class ProtectionOwnershipChartTests
{
    private static GanttChartRef Chart(int ordinal)
    {
        string sheet = ordinal == 1 ? "Gantt Data" : $"Gantt Data ({ordinal})";
        string table = ordinal == 1 ? "tblGanttData" : $"tblGanttData_{ordinal}";
        return new GanttChartRef(GanttChartId.New(), sheet, table);
    }

    [Fact]
    public void Ownership_is_remembered_per_chart()
    {
        ProtectionOwnershipSource source = new();
        GanttChartRef first = Chart(1);
        GanttChartRef second = Chart(2);

        source.Set(true, first);

        Assert.True(source.IsOwnedFor("Gantt Data"));
        Assert.False(source.IsOwnedFor("Gantt Data (2)"));
        Assert.False(source.IsOwnedFor(sheetName: null));

        source.Set(true, second);
        Assert.True(source.IsOwnedFor("Gantt Data (2)"));

        source.Set(false, first);
        Assert.False(source.IsOwnedFor("Gantt Data"));
        Assert.True(source.IsOwnedFor("Gantt Data (2)"));
    }

    [Fact]
    public void Ownership_is_case_insensitive_because_Excel_sheet_names_are()
    {
        ProtectionOwnershipSource source = new();
        source.Set(true, Chart(2));

        Assert.True(source.IsOwnedFor("GANTT DATA (2)"));
    }

    [Fact]
    public void Invalidating_forgets_every_chart()
    {
        ProtectionOwnershipSource source = new();
        source.Set(true);
        source.Set(true, Chart(2));

        source.InvalidateAll();

        Assert.False(source.AddInOwnsProtection);
        Assert.False(source.IsOwnedFor("Gantt Data (2)"));
    }

    [Fact]
    public void The_default_chart_keeps_the_original_single_flag_behaviour()
    {
        ProtectionOwnershipSource source = new();
        GanttChartRef defaultChart = new(GanttChartId.Default, "Gantt Data", "tblGanttData");

        source.Set(true, defaultChart);

        Assert.True(source.AddInOwnsProtection);
        Assert.True(source.IsOwnedFor(sheetName: null));
    }

    /// <summary>
    /// The safety fact: a guard asked about chart 2's sheet refuses it when only chart 1's
    /// protection is the add-in's own.
    /// </summary>
    [Fact]
    public void A_guard_answers_for_the_sheet_it_is_given()
    {
        Mock<Excel.Application> application = new();
        Mock<Excel.Workbook> workbook = new();
        Mock<Excel.Worksheet> firstSheet = new();
        Mock<Excel.Worksheet> secondSheet = new();
        _ = application.SetupGet(a => a.ActiveWorkbook).Returns(workbook.Object);
        _ = workbook.SetupGet(w => w.ProtectStructure).Returns(false);
        _ = firstSheet.SetupGet(s => s.Name).Returns("Gantt Data");
        _ = secondSheet.SetupGet(s => s.Name).Returns("Gantt Data (2)");

        ProtectionOwnershipSource source = new();
        source.Set(true, Chart(1));

        AlwaysProtectedGuard guard = new(application.Object, source);

        Assert.Equal(ProtectionGuardOutcome.NotProtected, guard.QueryTarget(firstSheet.Object));
        Assert.Equal(ProtectionGuardOutcome.SheetProtected, guard.QueryTarget(secondSheet.Object));
    }

    /// <summary>A guard whose target worksheet is always protected.</summary>
    private sealed class AlwaysProtectedGuard(object? application, IProtectionOwnershipSource source)
        : ExcelWorksheetProtectionGuard(application, source)
    {
        internal override bool IsWorksheetProtected(Excel._Worksheet worksheet) => true;
    }
}
