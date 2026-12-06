using GanttCreator.Core;

namespace GanttCreator.Office.ContractTests;

/// <summary>
/// Models the protection port for the refresh's arming step: it holds the two flags the host
/// reports, records every call in order, and can be made to refuse either write.
/// </summary>
/// <remarks>
/// The state is modelled rather than asserted through the calls alone, because the point of the
/// arming rule is the ORDER — lock, then read, then release, then protect — and a port that only
/// counted calls could not tell an unprotect-before-protect from a protect-after-protect.
/// </remarks>
internal sealed class FakeWorksheetProtectionPort : IWorksheetProtectionPort
{
    /// <summary>The state <see cref="Read"/> reports. A fresh sheet reports neither flag.</summary>
    public WorksheetProtectionState? State { get; set; } = new(false, false);

    /// <summary>The refusal <see cref="Protect"/> returns, or <see langword="null"/> to succeed.</summary>
    public ProtectionWriteRefusal? ProtectRefusal { get; set; }

    /// <summary>
    /// Whether <see cref="Protect"/> returns without applying any state, modelling a host that
    /// accepts the call and leaves the sheet unprotected (review F3). The port's contract reports
    /// that as a host refusal, so the fake returns one rather than success.
    /// </summary>
    public bool ProtectLeavesUnprotected { get; set; }

    /// <summary>The refusal <see cref="Unprotect"/> returns, or <see langword="null"/> to succeed.</summary>
    public ProtectionWriteRefusal? UnprotectRefusal { get; set; }

    /// <summary>
    /// Whether <see cref="Unprotect"/> returns success while the sheet stays protected, modelling the
    /// live host that returned without raising while the protection remained (R5.26 gate, 2026-12-06).
    /// </summary>
    public bool UnprotectLeavesProtected { get; set; }

    /// <summary>
    /// Whether every <see cref="Read"/> after the first returns <see langword="null"/>, modelling a
    /// sheet that becomes unreadable between the release and the post-release observation.
    /// </summary>
    public bool UnreadableAfterRelease { get; set; }

    /// <summary>Raised inside <see cref="Protect"/>, so a test can observe what had already run.</summary>
    public Action? OnProtect { get; set; }

    /// <summary>The calls this refresh made, in order.</summary>
    public List<string> Calls { get; } = [];

    /// <summary>How many times the sheet was protected.</summary>
    public int ProtectCount => Calls.Count(call => call == "Protect");

    /// <summary>Whether the last <see cref="Protect"/> was asked to unlock the table's cells.</summary>
    public bool? RepairCellsRequested { get; private set; }

    /// <summary>How many times the sheet was unprotected.</summary>
    public int UnprotectCount => Calls.Count(call => call == "Unprotect");

    /// <summary>The chart the last call named, or <see langword="null"/> for the first chart.</summary>
    public GanttChartRef? LastChartRequested { get; private set; }

    /// <summary>Every chart any call named, in order.</summary>
    public List<GanttChartRef?> ChartsRequested { get; } = [];

    /// <inheritdoc />
    public WorksheetProtectionState? Read(GanttChartRef? chart = null)
    {
        Calls.Add("Read");
        LastChartRequested = chart;
        ChartsRequested.Add(chart);
        int reads = Calls.Count(call => call == "Read");
        return UnreadableAfterRelease && reads > 1 ? null : State;
    }

    /// <inheritdoc />
    public ProtectionWriteOutcome Protect(bool repairCells = true, GanttChartRef? chart = null)
    {
        Calls.Add("Protect");
        LastChartRequested = chart;
        ChartsRequested.Add(chart);
        RepairCellsRequested = repairCells;
        OnProtect?.Invoke();
        if (ProtectRefusal is { } refusal)
        {
            return ProtectionWriteOutcome.Refused(refusal);
        }

        if (ProtectLeavesUnprotected)
        {
            return ProtectionWriteOutcome.Refused(ProtectionWriteRefusal.HostRejected);
        }

        State = new WorksheetProtectionState(true, true);
        return ProtectionWriteOutcome.Ok();
    }

    /// <inheritdoc />
    public ProtectionWriteOutcome Unprotect(GanttChartRef? chart = null)
    {
        Calls.Add("Unprotect");
        LastChartRequested = chart;
        ChartsRequested.Add(chart);
        if (UnprotectRefusal is { } refusal)
        {
            return ProtectionWriteOutcome.Refused(refusal);
        }

        if (!UnprotectLeavesProtected)
        {
            State = new WorksheetProtectionState(false, false);
        }

        return ProtectionWriteOutcome.Ok();
    }
}
