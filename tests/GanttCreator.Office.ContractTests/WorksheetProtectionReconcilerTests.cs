using GanttCreator.Core;

namespace GanttCreator.Office.ContractTests;

/// <summary>
/// The open-time reconcile (R5.26 D6): one ordered, success-gated
/// <c>Read → Unprotect → Protect(repairCells: true)</c> cycle that adopts passwordless protection
/// per chart and claims nothing it could not prove.
/// </summary>
/// <remarks>
/// The refusals are the point. A release refused by a password, a protect the host rejected, and a
/// sheet that cannot be read must all leave the chart unarmed and unowned, because the guard turns
/// "owned" into an authorisation. The type also takes no shape port, so no open can lock or move a
/// shape (review finding 10).
/// </remarks>
public class WorksheetProtectionReconcilerTests
{
    /// <summary>
    /// The protected sheet is released, re-protected with the table-cell repair, and then claimed.
    /// </summary>
    [Fact]
    public void TryAdopt_releases_then_protects_and_claims_the_chart()
    {
        FakeWorksheetProtectionPort port = Protected();
        WorksheetProtectionReconciler reconciler = Build(port, out ProtectionArmingState arming, out ProtectionOwnershipSource ownership);
        GanttChartRef chart = Chart('1', "Gantt 1");

        bool adopted = reconciler.TryAdopt(chart, protects: true);

        Assert.True(adopted);
        Assert.Equal(["Read", "Unprotect", "Read", "Protect"], port.Calls);
        Assert.True(port.RepairCellsRequested);
        Assert.True(arming.IsArmedFor(ProtectionArmingState.ArmingKeyFor(chart)));
        Assert.True(ownership.IsOwnedFor(chart));
        Assert.True(port.State!.ContentsProtected);
        Assert.True(port.State.ShapesProtected);
    }

    /// <summary>
    /// A password the add-in does not have refuses the release; nothing may be claimed.
    /// </summary>
    [Fact]
    public void TryAdopt_does_not_claim_ownership_when_the_release_is_refused()
    {
        FakeWorksheetProtectionPort port = Protected();
        port.UnprotectRefusal = ProtectionWriteRefusal.HostRejected;
        List<string> traces = [];
        WorksheetProtectionReconciler reconciler = Build(
            port, out ProtectionArmingState arming, out ProtectionOwnershipSource ownership, traces.Add);
        GanttChartRef chart = Chart('1', "Gantt 1");

        bool adopted = reconciler.TryAdopt(chart, protects: true);

        Assert.False(adopted);
        Assert.Equal(["Read", "Unprotect"], port.Calls);
        Assert.False(arming.IsArmedFor(ProtectionArmingState.ArmingKeyFor(chart)));
        Assert.False(ownership.IsOwnedFor(chart));
        Assert.Contains(
            traces,
            line => line.Contains("step=release", StringComparison.Ordinal));
    }

    /// <summary>
    /// A release that returns without raising while the sheet stays protected is not a release:
    /// nothing may be claimed, the window re-protects on the way out, and the real observed state is
    /// recorded (R5.26 live gate 2026-12-06; review F2).
    /// </summary>
    [Fact]
    public void TryAdopt_reprotects_when_the_release_cannot_be_confirmed()
    {
        FakeWorksheetProtectionPort port = Protected();
        port.UnprotectLeavesProtected = true;
        List<string> traces = [];
        WorksheetProtectionReconciler reconciler = Build(
            port, out ProtectionArmingState arming, out ProtectionOwnershipSource ownership, traces.Add);
        GanttChartRef chart = Chart('1', "Gantt 1");

        bool adopted = reconciler.TryAdopt(chart, protects: true);

        Assert.False(adopted);
        Assert.Equal(["Read", "Unprotect", "Read", "Protect"], port.Calls);
        Assert.Equal(1, port.ProtectCount);
        Assert.True(port.State!.ContentsProtected);
        Assert.True(port.State.ShapesProtected);
        Assert.False(arming.IsArmedFor(ProtectionArmingState.ArmingKeyFor(chart)));
        Assert.False(ownership.IsOwnedFor(chart));
        _ = Assert.Single(traces);
        Assert.Contains(
            traces,
            line => line.Contains("observed=contents=True shapes=True", StringComparison.Ordinal));
    }

    /// <summary>
    /// A post-release re-read that cannot read the sheet must still leave it protected: the window
    /// re-applies protection on the way out (review F2).
    /// </summary>
    [Fact]
    public void TryAdopt_reprotects_when_the_post_release_read_is_unreadable()
    {
        FakeWorksheetProtectionPort port = Protected();
        port.UnreadableAfterRelease = true;
        List<string> traces = [];
        WorksheetProtectionReconciler reconciler = Build(
            port, out ProtectionArmingState arming, out ProtectionOwnershipSource ownership, traces.Add);
        GanttChartRef chart = Chart('1', "Gantt 1");

        bool adopted = reconciler.TryAdopt(chart, protects: true);

        Assert.False(adopted);
        Assert.Equal(["Read", "Unprotect", "Read", "Protect"], port.Calls);
        Assert.Equal(1, port.ProtectCount);
        Assert.True(port.State!.ContentsProtected);
        Assert.True(port.State.ShapesProtected);
        Assert.False(arming.IsArmedFor(ProtectionArmingState.ArmingKeyFor(chart)));
        Assert.False(ownership.IsOwnedFor(chart));
        Assert.Contains(
            traces,
            line => line.Contains("step=release observed=unreadable", StringComparison.Ordinal));
    }

    /// <summary>
    /// A release the host is observed to have applied is the proof that lets the chart be claimed.
    /// </summary>
    [Fact]
    public void TryAdopt_claims_when_the_release_is_observably_effective()
    {
        FakeWorksheetProtectionPort port = Protected();
        WorksheetProtectionReconciler reconciler = Build(
            port, out ProtectionArmingState arming, out ProtectionOwnershipSource ownership);
        GanttChartRef chart = Chart('1', "Gantt 1");

        bool adopted = reconciler.TryAdopt(chart, protects: true);

        Assert.True(adopted);
        Assert.Equal(["Read", "Unprotect", "Read", "Protect"], port.Calls);
        Assert.True(arming.IsArmedFor(ProtectionArmingState.ArmingKeyFor(chart)));
        Assert.True(ownership.IsOwnedFor(chart));
    }

    /// <summary>
    /// A refused protect after a successful release clears the arming and claims nothing.
    /// </summary>
    [Fact]
    public void TryAdopt_does_not_claim_ownership_when_the_protect_is_refused()
    {
        FakeWorksheetProtectionPort port = Protected();
        port.ProtectRefusal = ProtectionWriteRefusal.HostRejected;
        List<string> traces = [];
        WorksheetProtectionReconciler reconciler = Build(
            port, out ProtectionArmingState arming, out ProtectionOwnershipSource ownership, traces.Add);
        GanttChartRef chart = Chart('1', "Gantt 1");

        bool adopted = reconciler.TryAdopt(chart, protects: true);

        Assert.False(adopted);
        Assert.Equal(["Read", "Unprotect", "Read", "Protect"], port.Calls);
        Assert.False(arming.IsArmedFor(ProtectionArmingState.ArmingKeyFor(chart)));
        Assert.False(ownership.IsOwnedFor(chart));
        Assert.Contains(
            traces,
            line => line.Contains("step=protect", StringComparison.Ordinal));
    }

    /// <summary>
    /// A protect that returns without applying any state is a refusal: nothing is claimed and the
    /// one protect-refusal line is recorded (review F3).
    /// </summary>
    [Fact]
    public void TryAdopt_does_not_claim_when_the_protect_leaves_the_sheet_unprotected()
    {
        FakeWorksheetProtectionPort port = Protected();
        port.ProtectLeavesUnprotected = true;
        List<string> traces = [];
        WorksheetProtectionReconciler reconciler = Build(
            port, out ProtectionArmingState arming, out ProtectionOwnershipSource ownership, traces.Add);
        GanttChartRef chart = Chart('1', "Gantt 1");

        bool adopted = reconciler.TryAdopt(chart, protects: true);

        Assert.False(adopted);
        Assert.Equal(["Read", "Unprotect", "Read", "Protect"], port.Calls);
        Assert.False(arming.IsArmedFor(ProtectionArmingState.ArmingKeyFor(chart)));
        Assert.False(ownership.IsOwnedFor(chart));
        _ = Assert.Single(traces);
        Assert.Contains(
            traces,
            line => line.Contains("step=protect", StringComparison.Ordinal));
    }

    /// <summary>The workbook opted out, so the reconcile makes no host call at all.</summary>
    [Fact]
    public void TryAdopt_no_op_when_the_marker_is_false()
    {
        FakeWorksheetProtectionPort port = Protected();
        WorksheetProtectionReconciler reconciler = Build(port, out _, out ProtectionOwnershipSource ownership);
        GanttChartRef chart = Chart('1', "Gantt 1");

        bool adopted = reconciler.TryAdopt(chart, protects: false);

        Assert.False(adopted);
        Assert.Empty(port.Calls);
        Assert.False(ownership.IsOwnedFor(chart));
    }

    /// <summary>An already-unprotected sheet is the user's choice and is not re-protected.</summary>
    [Fact]
    public void TryAdopt_no_op_when_the_sheet_is_not_protected()
    {
        FakeWorksheetProtectionPort port = new() { State = new WorksheetProtectionState(false, false) };
        WorksheetProtectionReconciler reconciler = Build(port, out _, out ProtectionOwnershipSource ownership);
        GanttChartRef chart = Chart('1', "Gantt 1");

        bool adopted = reconciler.TryAdopt(chart, protects: true);

        Assert.False(adopted);
        Assert.Equal(["Read"], port.Calls);
        Assert.False(ownership.IsOwnedFor(chart));
    }

    /// <summary>Entry is idempotent: an already-armed chart costs no host call.</summary>
    [Fact]
    public void TryAdopt_no_op_when_the_chart_is_already_armed()
    {
        FakeWorksheetProtectionPort port = Protected();
        WorksheetProtectionReconciler reconciler = Build(port, out ProtectionArmingState arming, out ProtectionOwnershipSource ownership);
        GanttChartRef chart = Chart('1', "Gantt 1");
        arming.MarkArmedFor(ProtectionArmingState.ArmingKeyFor(chart));

        bool adopted = reconciler.TryAdopt(chart, protects: true);

        Assert.False(adopted);
        Assert.Empty(port.Calls);
        Assert.False(ownership.IsOwnedFor(chart));
    }

    /// <summary>An unreadable sheet cannot be proven, so it is never claimed.</summary>
    [Fact]
    public void TryAdopt_no_op_when_the_sheet_cannot_be_read()
    {
        FakeWorksheetProtectionPort port = new() { State = null };
        WorksheetProtectionReconciler reconciler = Build(port, out ProtectionArmingState arming, out ProtectionOwnershipSource ownership);
        GanttChartRef chart = Chart('1', "Gantt 1");

        bool adopted = reconciler.TryAdopt(chart, protects: true);

        Assert.False(adopted);
        Assert.Equal(["Read"], port.Calls);
        Assert.False(arming.IsArmedFor(ProtectionArmingState.ArmingKeyFor(chart)));
        Assert.False(ownership.IsOwnedFor(chart));
    }

    /// <summary>A stale ownership fact is cleared when the release is refused.</summary>
    [Fact]
    public void TryAdopt_clears_a_stale_ownership_fact_when_the_release_is_refused()
    {
        FakeWorksheetProtectionPort port = Protected();
        port.UnprotectRefusal = ProtectionWriteRefusal.HostRejected;
        WorksheetProtectionReconciler reconciler = Build(port, out _, out ProtectionOwnershipSource ownership);
        GanttChartRef chart = Chart('1', "Gantt 1");
        ownership.Set(true, chart);
        Assert.True(ownership.IsOwnedFor(chart));

        bool adopted = reconciler.TryAdopt(chart, protects: true);

        Assert.False(adopted);
        Assert.False(ownership.IsOwnedFor(chart));
    }

    /// <summary>A second adopt for the same chart makes no host call.</summary>
    [Fact]
    public void A_second_adopt_makes_no_host_call()
    {
        FakeWorksheetProtectionPort port = Protected();
        WorksheetProtectionReconciler reconciler = Build(port, out _, out _);
        GanttChartRef chart = Chart('1', "Gantt 1");
        Assert.True(reconciler.TryAdopt(chart, protects: true));
        port.Calls.Clear();

        bool adopted = reconciler.TryAdopt(chart, protects: true);

        Assert.False(adopted);
        Assert.Empty(port.Calls);
    }

    /// <summary>
    /// The only host surface is the protection port: the recorded calls are exactly the one cycle,
    /// and the type holds no shape writer to call.
    /// </summary>
    [Fact]
    public void Adopt_touches_only_the_protection_port()
    {
        FakeWorksheetProtectionPort port = Protected();
        WorksheetProtectionReconciler reconciler = Build(port, out _, out _);

        _ = reconciler.TryAdopt(Chart('1', "Gantt 1"), protects: true);

        Assert.Equal(["Read", "Unprotect", "Read", "Protect"], port.Calls);
    }

    /// <summary>Adopting chart two leaves chart one armed and owned.</summary>
    [Fact]
    public void Adopt_for_chart_two_leaves_chart_one_armed_and_owned()
    {
        FakeWorksheetProtectionPort port = Protected();
        WorksheetProtectionReconciler reconciler = Build(port, out ProtectionArmingState arming, out ProtectionOwnershipSource ownership);
        GanttChartRef chartOne = Chart('1', "Gantt 1");
        GanttChartRef chartTwo = Chart('2', "Gantt 2");

        Assert.True(reconciler.TryAdopt(chartOne, protects: true));
        Assert.True(port.State!.ContentsProtected);

        Assert.True(reconciler.TryAdopt(chartTwo, protects: true));

        Assert.True(arming.IsArmedFor(ProtectionArmingState.ArmingKeyFor(chartOne)));
        Assert.True(ownership.IsOwnedFor(chartOne));
        Assert.True(arming.IsArmedFor(ProtectionArmingState.ArmingKeyFor(chartTwo)));
        Assert.True(ownership.IsOwnedFor(chartTwo));
        Assert.Equal(
            [chartOne, chartOne, chartOne, chartOne, chartTwo, chartTwo, chartTwo, chartTwo],
            port.ChartsRequested);
    }

    /// <summary>
    /// A sentinel release that leaves the sheet protected is a host refusal: the reconcile reports
    /// <c>HostRejected</c>, arms nothing and owns nothing, so the guard keeps the typed
    /// <c>TargetProtected</c> answer asserted end-to-end by
    /// <c>GanttRefreshOrchestratorTests.A_refused_release_that_returns_silently_still_yields_target_protected</c>.
    /// </summary>
    [Fact]
    public void A_sentinel_release_that_leaves_the_sheet_protected_is_HostRejected_and_claims_nothing()
    {
        FakeWorksheetProtectionPort port = Protected();
        port.UnprotectLeavesProtected = true;
        List<string> traces = [];
        WorksheetProtectionReconciler reconciler = Build(
            port, out ProtectionArmingState arming, out ProtectionOwnershipSource ownership, traces.Add);
        GanttChartRef chart = Chart('1', "Gantt 1");

        bool adopted = reconciler.TryAdopt(chart, protects: true);

        Assert.False(adopted);
        Assert.Equal(["Read", "Unprotect", "Read", "Protect"], port.Calls);
        Assert.Equal(1, port.ProtectCount);
        Assert.True(port.State!.ContentsProtected);
        Assert.True(port.State.ShapesProtected);
        Assert.False(arming.IsArmedFor(ProtectionArmingState.ArmingKeyFor(chart)));
        Assert.False(ownership.IsOwnedFor(chart));
        Assert.Contains(
            traces,
            line => line.Contains("refused=HostRejected step=release", StringComparison.Ordinal));
    }

    private static FakeWorksheetProtectionPort Protected() =>
        new() { State = new WorksheetProtectionState(ContentsProtected: true, ShapesProtected: true) };

    private static GanttChartRef Chart(char digit, string sheetName) =>
        new(GanttChartId.Parse("C-" + new string(digit, 32)), sheetName, "tblGanttData");

    private static WorksheetProtectionReconciler Build(
        FakeWorksheetProtectionPort port,
        out ProtectionArmingState arming,
        out ProtectionOwnershipSource ownership,
        Action<string>? trace = null)
    {
        arming = new ProtectionArmingState();
        ownership = new ProtectionOwnershipSource();
        return new WorksheetProtectionReconciler(port, arming, ownership, trace);
    }
}
