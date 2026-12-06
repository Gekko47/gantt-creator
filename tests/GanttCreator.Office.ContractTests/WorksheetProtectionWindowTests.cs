using GanttCreator.Core;

namespace GanttCreator.Office.ContractTests;

/// <summary>
/// The release window is what makes a protected sheet writable at all: the live measurement shows a
/// protected sheet refuses shape creation, movement and row insertion, so every write phase runs
/// inside one of these.
/// </summary>
/// <remarks>
/// The nesting tests are the ones that matter. A command opens the window, the refresh it triggers
/// opens it again, and only the outermost scope may re-protect — otherwise the refresh would lock the
/// sheet while the command that caused it still has a row to write.
/// </remarks>
public class WorksheetProtectionWindowTests
{
    [Fact]
    public void Opening_and_closing_an_armed_window_releases_then_protects_once()
    {
        FakeWorksheetProtectionPort port = new();
        ProtectionArmingState state = new();
        state.MarkArmed();
        WorksheetProtectionWindow window = new(port, state);

        using (window.Open())
        {
            Assert.False(port.State!.ContentsProtected);
        }

        Assert.Equal(["Unprotect", "Protect"], port.Calls);
        Assert.True(port.State!.ContentsProtected);
        Assert.True(state.IsArmed);
    }

    [Fact]
    public void An_unarmed_window_makes_no_host_call()
    {
        FakeWorksheetProtectionPort port = new();
        ProtectionArmingState state = new();

        using (new WorksheetProtectionWindow(port, state).Open())
        {
        }

        Assert.Empty(port.Calls);
    }

    /// <summary>
    /// The first refresh of a session arms INSIDE the window, so the window has to protect on the way
    /// out even though nothing was armed on the way in.
    /// </summary>
    [Fact]
    public void A_window_that_arms_inside_itself_protects_when_it_closes()
    {
        FakeWorksheetProtectionPort port = new();
        ProtectionArmingState state = new();
        WorksheetProtectionWindow window = new(port, state);

        using (window.Open())
        {
            state.MarkArmed();
        }

        Assert.Equal(["Protect"], port.Calls);
        Assert.True(port.State!.ContentsProtected);
    }

    [Fact]
    public void A_nested_window_releases_and_protects_exactly_once()
    {
        FakeWorksheetProtectionPort port = new();
        ProtectionArmingState state = new();
        state.MarkArmed();
        WorksheetProtectionWindow window = new(port, state);

        using (window.Open())
        {
            using (window.Open())
            {
                Assert.False(port.State!.ContentsProtected);
            }

            // The inner scope closing must NOT re-protect: the outer one is still writing.
            Assert.False(port.State!.ContentsProtected);
        }

        Assert.Equal(["Unprotect", "Protect"], port.Calls);
        Assert.True(port.State!.ContentsProtected);
    }

    [Fact]
    public void Disposing_a_scope_twice_re_protects_only_once()
    {
        FakeWorksheetProtectionPort port = new();
        ProtectionArmingState state = new();
        state.MarkArmed();
        WorksheetProtectionWindow window = new(port, state);

        IDisposable scope = window.Open();
        scope.Dispose();
        scope.Dispose();

        Assert.Equal(["Unprotect", "Protect"], port.Calls);
    }

    /// <summary>
    /// A refused release is recorded and the write continues; the host will refuse the write itself,
    /// which is a truer signal than this method hiding it.
    /// </summary>
    [Fact]
    public void A_refused_release_is_recorded_and_the_window_still_protects_on_close()
    {
        FakeWorksheetProtectionPort port = new()
        {
            UnprotectRefusal = ProtectionWriteRefusal.HostRejected,
        };
        ProtectionArmingState state = new();
        state.MarkArmed();
        List<string> traces = [];
        WorksheetProtectionWindow window = new(port, state, chart: null, trace: traces.Add);

        using (window.Open())
        {
        }

        Assert.Contains(
            traces,
            line => line.Contains("window release refused=HostRejected", StringComparison.Ordinal));
        Assert.Equal(["Unprotect", "Protect"], port.Calls);
    }

    /// <summary>
    /// Arming is invalidated while the window is open (the user turned the setting off), so the close
    /// must not re-protect a sheet the user now owns.
    /// </summary>
    [Fact]
    public void A_window_that_loses_the_arming_does_not_protect_on_close()
    {
        FakeWorksheetProtectionPort port = new();
        ProtectionArmingState state = new();
        state.MarkArmed();
        WorksheetProtectionWindow window = new(port, state);

        using (window.Open())
        {
            state.Invalidate();
        }

        Assert.Equal(["Unprotect"], port.Calls);
        Assert.False(port.State!.ContentsProtected);
    }

    /// <summary>
    /// The repair path must get past protection left by a previous session, which the add-in never
    /// armed in this one, and must leave the sheet exactly as protected as it found it
    /// (ADR-0011 amendment 2026-11-21).
    /// </summary>
    [Fact]
    public void A_window_asked_to_release_foreign_protection_restores_it_on_close()
    {
        FakeWorksheetProtectionPort port = new() { State = new WorksheetProtectionState(true, true) };
        ProtectionArmingState state = new();
        WorksheetProtectionWindow window = new(port, state);

        using (window.Open(repairCells: true, releaseForeignProtection: true))
        {
            Assert.False(port.State.ContentsProtected);
        }

        Assert.Equal(["Read", "Unprotect", "Protect"], port.Calls);
        Assert.True(port.State.ContentsProtected);
        Assert.True(port.RepairCellsRequested);
        Assert.False(state.IsArmed);
    }

    /// <summary>
    /// A sheet that is already open is left alone: the foreign mode costs one read, not a
    /// release-then-protect cycle that would apply protection the user did not have.
    /// </summary>
    [Fact]
    public void A_window_asked_to_release_foreign_protection_leaves_an_open_sheet_alone()
    {
        FakeWorksheetProtectionPort port = new();
        WorksheetProtectionWindow window = new(port, new ProtectionArmingState());

        using (window.Open(repairCells: true, releaseForeignProtection: true))
        {
        }

        Assert.Equal(["Read"], port.Calls);
        Assert.False(port.State!.ContentsProtected);
    }

    /// <summary>
    /// A protection the window cannot release (a password the add-in does not have) leaves the sheet
    /// as it was, and the close must not claim to have restored anything.
    /// </summary>
    [Fact]
    public void A_refused_foreign_release_does_not_protect_on_close()
    {
        FakeWorksheetProtectionPort port = new()
        {
            State = new WorksheetProtectionState(true, true),
            UnprotectRefusal = ProtectionWriteRefusal.HostRejected,
        };
        List<string> traces = [];
        WorksheetProtectionWindow window = new(
            port,
            new ProtectionArmingState(),
            chart: null,
            trace: traces.Add);

        using (window.Open(repairCells: true, releaseForeignProtection: true))
        {
        }

        Assert.Equal(["Read", "Unprotect"], port.Calls);
        Assert.True(port.State.ContentsProtected);
        Assert.Contains(
            traces,
            line => line.Contains("window release refused=HostRejected", StringComparison.Ordinal));
    }

    /// <summary>
    /// A window belongs to one chart: arming chart A must not make a window opened for chart B
    /// think B is armed and release its sheet (ADR-0078 D7).
    /// </summary>
    [Fact]
    public void A_window_opened_for_one_chart_ignores_another_charts_arming()
    {
        FakeWorksheetProtectionPort port = new();
        ProtectionArmingState state = new();
        GanttChartRef chartA = new(GanttChartId.New(), "Gantt A", "tblGanttData_2");
        GanttChartRef chartB = new(GanttChartId.New(), "Gantt B", "tblGanttData_3");
        state.MarkArmedFor(chartA.Id);
        WorksheetProtectionWindow windowB = new(port, state, chartB);

        using (windowB.Open())
        {
        }

        // B is not armed and no foreign release was asked for, so the window is inert.
        Assert.Empty(port.Calls);

        WorksheetProtectionWindow windowA = new(port, state, chartA);
        using (windowA.Open())
        {
            Assert.Equal(["Unprotect"], port.Calls);
            Assert.Equal(chartA, port.LastChartRequested);
        }

        Assert.Equal(["Unprotect", "Protect"], port.Calls);
        Assert.Equal(chartA, port.LastChartRequested);
    }

    /// <summary>
    /// A refused close protect invalidates the chart's arming (R5.26 D9): the sheet is left
    /// released, so the session must not keep believing the protection is its own.
    /// </summary>
    [Fact]
    public void A_refused_protect_at_close_invalidates_the_arming()
    {
        FakeWorksheetProtectionPort port = new()
        {
            ProtectRefusal = ProtectionWriteRefusal.HostRejected,
        };
        ProtectionArmingState state = new();
        state.MarkArmed();
        WorksheetProtectionWindow window = new(port, state);

        using (window.Open())
        {
        }

        Assert.False(state.IsArmed);
        Assert.False(port.State!.ContentsProtected);
        Assert.Equal(["Unprotect", "Protect"], port.Calls);
    }

    /// <summary>
    /// The invalidation records exactly one diagnostic line, so a failed close is diagnosable and
    /// cannot be mistaken for a successful re-protect.
    /// </summary>
    [Fact]
    public void A_refused_protect_at_close_is_recorded_once()
    {
        FakeWorksheetProtectionPort port = new()
        {
            ProtectRefusal = ProtectionWriteRefusal.HostRejected,
        };
        ProtectionArmingState state = new();
        state.MarkArmed();
        List<string> traces = [];
        WorksheetProtectionWindow window = new(port, state, chart: null, trace: traces.Add);

        using (window.Open())
        {
        }

        Assert.Equal(
            1,
            traces.Count(line => line.Contains("refused=", StringComparison.Ordinal)
                && line.Contains("arming=invalidated", StringComparison.Ordinal)));
    }

    /// <summary>
    /// A refused close protect clears BOTH session memories, so the guard cannot authorise a sheet
    /// the add-in no longer protects (review F4).
    /// </summary>
    [Fact]
    public void A_refused_protect_at_close_clears_ownership_and_arming()
    {
        FakeWorksheetProtectionPort port = new()
        {
            ProtectRefusal = ProtectionWriteRefusal.HostRejected,
        };
        ProtectionArmingState state = new();
        state.MarkArmed();
        ProtectionOwnershipSource ownership = new();
        ownership.Set(true);
        WorksheetProtectionWindow window = new(
            port, state, chart: null, trace: null, ownership: ownership);

        using (window.Open())
        {
        }

        Assert.False(state.IsArmed);
        Assert.False(ownership.AddInOwnsProtection);
    }

    /// <summary>
    /// The successful counterpart: a close that protects leaves both memories set (review F4).
    /// </summary>
    [Fact]
    public void A_successful_close_leaves_ownership_and_arming_true()
    {
        FakeWorksheetProtectionPort port = new();
        ProtectionArmingState state = new();
        state.MarkArmed();
        ProtectionOwnershipSource ownership = new();
        ownership.Set(true);
        WorksheetProtectionWindow window = new(
            port, state, chart: null, trace: null, ownership: ownership);

        using (window.Open())
        {
        }

        Assert.True(state.IsArmed);
        Assert.True(ownership.AddInOwnsProtection);
    }
}
