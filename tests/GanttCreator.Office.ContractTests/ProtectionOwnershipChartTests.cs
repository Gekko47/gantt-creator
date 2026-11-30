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

    /// <summary>
    /// The primary chart as the product resolves it: no <c>GanttCreator.ChartId</c> name, so `Default`.
    /// </summary>
    /// <remarks>
    /// The shape matters. Every earlier fact modelled "chart 1" with `GanttChartId.New()`, which takes the
    /// id-set branch, so the facts could not see the default-chart path at all — the reason the live refusal
    /// on the primary chart had no failing test (plan §15 R8, §14.3 item 6).
    /// </remarks>
    private static GanttChartRef DefaultChart() =>
        new(GanttChartId.Default, "Gantt Data", "tblGanttData");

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
    /// Ownership is answered by chart id, so the primary chart's sheet is owned by its CHART.
    /// </summary>
    /// <remarks>
    /// The live defect this pins: the default chart recorded ownership in `_defaultChartOwned` while the
    /// guard asked by sheet name and consulted the name set, which never held `"Gantt Data"` — so a protected
    /// primary chart answered "not ours" and column visibility, label position and style-key writes refused
    /// with `TargetProtected` while the same writes worked on a duplicate.
    /// </remarks>
    [Fact]
    public void Ownership_is_remembered_by_chart_id()
    {
        ProtectionOwnershipSource source = new();
        GanttChartRef first = DefaultChart();
        GanttChartRef second = Chart(2);

        source.Set(true, first);

        Assert.True(source.IsOwnedFor(first));
        Assert.True(source.IsOwnedFor(DefaultChart()));
        Assert.False(source.IsOwnedFor(second));

        source.Set(true, second);
        Assert.True(source.IsOwnedFor(second));

        source.Set(false, first);
        Assert.False(source.IsOwnedFor(first));
        Assert.True(source.IsOwnedFor(second));
    }

    /// <summary>A rename does not change which chart owns its protection (plan §15 R8 fact c).</summary>
    [Fact]
    public void A_renamed_default_chart_stays_owned()
    {
        ProtectionOwnershipSource source = new();
        GanttChartRef recorded = DefaultChart();
        GanttChartRef renamed = new(GanttChartId.Default, "Schedule", "tblGanttData");

        Assert.False(source.IsOwnedFor(renamed));

        source.Set(true, recorded);

        Assert.True(source.IsOwnedFor(renamed));
    }

    /// <summary>The same for an identified chart, whose id is its own.</summary>
    [Fact]
    public void A_renamed_identified_chart_stays_owned()
    {
        ProtectionOwnershipSource source = new();
        GanttChartId id = GanttChartId.New();

        source.Set(true, new GanttChartRef(id, "Gantt Data (2)", "tblGanttData_2"));

        Assert.True(source.IsOwnedFor(new GanttChartRef(id, "Phase 2", "tblGanttData_2")));
    }

    /// <summary>
    /// The legacy single-argument <c>Set</c> answers only the default chart, so the hole cannot be reopened
    /// by a caller that forgets the chart (plan §15 R8 fact d).
    /// </summary>
    [Fact]
    public void The_legacy_single_argument_set_answers_only_the_default_chart()
    {
        ProtectionOwnershipSource source = new();

        source.Set(true);

        Assert.True(source.IsOwnedFor(DefaultChart()));
        Assert.False(source.IsOwnedFor(Chart(2)));
    }

    /// <summary>
    /// The guard authorises the sheet a pass will write by its chart, on the live shape of the defect.
    /// </summary>
    /// <remarks>
    /// `AlwaysProtectedGuard` reports every worksheet as protected, which is the state a completed pass
    /// leaves behind. With ownership recorded for the chart, the write is authorised — including for a
    /// renamed sheet — and a chart the add-in does not own still refuses. This is the fact that reproduces
    /// the owner's primary-chart refusal; before C6a it answered `SheetProtected` for the first assertion.
    /// </remarks>
    [Fact]
    public void QueryTargetForChart_authorises_the_chart_the_add_in_owns()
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
        source.Set(true, DefaultChart());

        AlwaysProtectedGuard guard = new(application.Object, source);

        Assert.Equal(
            ProtectionGuardOutcome.NotProtected,
            guard.QueryTarget(new ProtectionTarget(
                firstSheet.Object,
                new GanttChartRef(GanttChartId.Default, "Schedule", "tblGanttData"))));
        Assert.Equal(
            ProtectionGuardOutcome.SheetProtected,
            guard.QueryTarget(new ProtectionTarget(secondSheet.Object, Chart(2))));
    }

    /// <summary>
    /// A target that names neither a chart nor a worksheet cannot be authorised, so it reports no
    /// active workbook rather than silently falling back to the active sheet (plan §15 C6a.2).
    /// </summary>
    [Fact]
    public void A_target_with_neither_chart_nor_worksheet_reports_no_active_workbook()
    {
        Mock<Excel.Application> application = new();
        Mock<Excel.Workbook> workbook = new();
        _ = application.SetupGet(a => a.ActiveWorkbook).Returns(workbook.Object);
        _ = workbook.SetupGet(w => w.ProtectStructure).Returns(false);

        ProtectionOwnershipSource source = new();
        source.Set(true, DefaultChart());

        AlwaysProtectedGuard guard = new(application.Object, source);

        Assert.Equal(
            ProtectionGuardOutcome.NoActiveWorkbook,
            guard.QueryTarget(new ProtectionTarget(null, null)));
    }

    /// <summary>
    /// A chart-less ownership question is a programming error, not a silent "not owned", so a
    /// caller cannot authorise or refuse a write by omitting the chart (plan §15 C6a.1).
    /// </summary>
    [Fact]
    public void IsOwnedFor_rejects_a_null_chart()
    {
        ProtectionOwnershipSource source = new();

        _ = Assert.Throws<ArgumentNullException>(() => source.IsOwnedFor((GanttChartRef)null!));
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
