namespace GanttCreator.Office.ContractTests;

/// <summary>
/// The refresh arm path's success gate (ADR-0055, R5.26 D1): the add-in marks a chart armed only
/// after it has read the sheet and either found it unprotected or released it successfully.
/// </summary>
/// <remarks>
/// The refused-release facts are the P0 regression: the old code marked armed unconditionally, so
/// the orchestrator claimed ownership of protection the add-in could not release (a password) and
/// its guard turned the actionable <c>TargetProtected</c> refusal into a raw host error halfway
/// through a write. An unreadable sheet is refused for the same reason: arming must describe a
/// state that was actually observed.
/// </remarks>
public class WorksheetProtectionArmingTests
{
    /// <summary>
    /// A password-protected sheet refuses the release, so nothing may be claimed.
    /// </summary>
    [Fact]
    public void Arm_does_not_mark_armed_when_the_release_is_refused()
    {
        FakeWorksheetProtectionPort port = new()
        {
            State = new WorksheetProtectionState(ContentsProtected: true, ShapesProtected: true),
            UnprotectRefusal = ProtectionWriteRefusal.HostRejected,
        };
        WorksheetProtectionArming arming = Build(port, out _, out _);

        arming.Arm(protects: true);

        Assert.False(arming.IsArmed);
        Assert.Equal(["Read", "Unprotect"], port.Calls);
    }

    /// <summary>
    /// A release that returns without raising while the sheet stays protected is not a release:
    /// the chart stays unarmed, no shape is locked, and the observed state is recorded
    /// (R5.26 live gate, 2026-12-06).
    /// </summary>
    [Fact]
    public void Arm_does_not_mark_armed_when_the_release_leaves_the_sheet_protected()
    {
        FakeWorksheetProtectionPort port = new()
        {
            State = new WorksheetProtectionState(ContentsProtected: true, ShapesProtected: true),
            UnprotectLeavesProtected = true,
        };
        List<string> traces = [];
        WorksheetProtectionArming arming = Build(port, out FakeShapeWritePort shapes, out _, traces.Add);

        arming.Arm(protects: true);

        Assert.False(arming.IsArmed);
        Assert.Equal(["Read", "Unprotect", "Read"], port.Calls);
        Assert.Equal(0, shapes.LockOwnedShapesCallCount);
        Assert.Contains(
            traces,
            line => line.Contains(
                "release-unobserved observed=contents=True shapes=True",
                StringComparison.Ordinal));
        Assert.DoesNotContain(
            traces,
            line => line.Contains("gantt.protection armed", StringComparison.Ordinal));
    }

    /// <summary>
    /// A sheet that cannot be read is not a sheet the add-in can prove it owns.
    /// </summary>
    [Fact]
    public void Arm_does_not_mark_armed_when_the_sheet_cannot_be_read()
    {
        FakeWorksheetProtectionPort port = new() { State = null };
        List<string> traces = [];
        WorksheetProtectionArming arming = Build(port, out _, out _, traces.Add);

        arming.Arm(protects: true);

        Assert.False(arming.IsArmed);
        Assert.DoesNotContain("Unprotect", port.Calls);
        Assert.Contains(
            traces,
            line => line.Contains("arm refused=WorksheetMissing", StringComparison.Ordinal));
    }

    /// <summary>
    /// A refused release records the state it read and one refusal line, not a duplicate
    /// <c>reprotect</c> line as well (review F7).
    /// </summary>
    [Fact]
    public void Arm_records_one_refusal_line_when_the_release_is_refused()
    {
        FakeWorksheetProtectionPort port = new()
        {
            State = new WorksheetProtectionState(ContentsProtected: true, ShapesProtected: true),
            UnprotectRefusal = ProtectionWriteRefusal.HostRejected,
        };
        List<string> traces = [];
        WorksheetProtectionArming arming = Build(port, out _, out _, traces.Add);

        arming.Arm(protects: true);

        Assert.DoesNotContain(traces, line => line.Contains("reprotect", StringComparison.Ordinal));
        _ = Assert.Single(
            traces,
            line => line.Contains("not-owned reason=release-refused", StringComparison.Ordinal));
        _ = Assert.Single(
            traces,
            line => line.Contains("gantt.protection arm contents=", StringComparison.Ordinal));
    }

    /// <summary>
    /// The shape sweep belongs to the release's success path, so a refused release never reaches it.
    /// </summary>
    [Fact]
    public void Arm_never_locks_shapes_when_the_release_is_refused()
    {
        FakeWorksheetProtectionPort port = new()
        {
            State = new WorksheetProtectionState(ContentsProtected: true, ShapesProtected: true),
            UnprotectRefusal = ProtectionWriteRefusal.HostRejected,
        };
        WorksheetProtectionArming arming = Build(port, out FakeShapeWritePort shapes, out _);

        arming.Arm(protects: true);

        Assert.Equal(0, shapes.LockOwnedShapesCallCount);
    }

    /// <summary>
    /// An already-unprotected sheet needs no release, so the unchanged lock-then-mark order runs.
    /// </summary>
    [Fact]
    public void Arm_marks_armed_and_locks_when_the_sheet_is_already_unprotected()
    {
        FakeWorksheetProtectionPort port = new() { State = new WorksheetProtectionState(false, false) };
        WorksheetProtectionArming arming = Build(port, out FakeShapeWritePort shapes, out _);

        arming.Arm(protects: true);

        Assert.True(arming.IsArmed);
        Assert.Equal(["Read"], port.Calls);
        Assert.Equal(1, shapes.LockOwnedShapesCallCount);
    }

    /// <summary>
    /// A successful release is the proof that the protection is the user's passwordless sheet,
    /// so arming and the shape lock proceed.
    /// </summary>
    [Fact]
    public void Arm_marks_armed_after_releasing_a_protected_sheet()
    {
        FakeWorksheetProtectionPort port = new()
        {
            State = new WorksheetProtectionState(ContentsProtected: true, ShapesProtected: true),
        };
        WorksheetProtectionArming arming = Build(port, out FakeShapeWritePort shapes, out _);

        arming.Arm(protects: true);

        Assert.True(arming.IsArmed);
        Assert.Equal(["Read", "Unprotect", "Read"], port.Calls);
        Assert.Equal(1, shapes.LockOwnedShapesCallCount);
        Assert.False(port.State.ContentsProtected);
    }

    /// <summary>
    /// An opt-out after arming releases the sheet and forgets the chart, as before.
    /// </summary>
    [Fact]
    public void Arm_releases_and_forgets_when_the_workbook_opts_out()
    {
        FakeWorksheetProtectionPort port = new()
        {
            State = new WorksheetProtectionState(ContentsProtected: true, ShapesProtected: true),
        };
        WorksheetProtectionArming arming = Build(port, out _, out _);
        arming.Arm(protects: true);
        Assert.True(arming.IsArmed);

        arming.Arm(protects: false);

        Assert.Equal(["Read", "Unprotect", "Read", "Unprotect"], port.Calls);
        Assert.False(arming.IsArmed);
        Assert.False(port.State.ContentsProtected);
    }

    private static WorksheetProtectionArming Build(
        FakeWorksheetProtectionPort port,
        out FakeShapeWritePort shapes,
        out ProtectionArmingState state,
        Action<string>? trace = null)
    {
        shapes = new FakeShapeWritePort();
        state = new ProtectionArmingState();
        return new WorksheetProtectionArming(
            port,
            shapes,
            state,
            trace,
            new ProtectionPreferences());
    }
}
