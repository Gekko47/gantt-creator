namespace GanttCreator.Core.Operations;

/// <summary>
/// The outcome of one cooperative checkpoint on a long-running operation (R9.1).
/// </summary>
public enum OperationCheckpointDecision
{
    /// <summary>The operation may continue.</summary>
    Continue = 0,

    /// <summary>The operation's caller asked it to stop.</summary>
    Cancelled = 1,

    /// <summary>The operation exceeded its deadline.</summary>
    DeadlineExceeded = 2,
}

/// <summary>
/// The result of checking an <see cref="OperationBudget"/> at one named point (R9.1).
/// </summary>
/// <param name="Decision">What the checkpoint decided.</param>
/// <param name="Name">The caller-owned checkpoint name, a lowercase dot-separated token.</param>
/// <param name="Elapsed">The operation's elapsed time at the checkpoint.</param>
public readonly record struct OperationCheckpointResult(
    OperationCheckpointDecision Decision,
    string Name,
    TimeSpan Elapsed)
{
    /// <summary>
    /// Gets whether the operation must stop: <see langword="true"/> for every decision except
    /// <see cref="OperationCheckpointDecision.Continue"/>.
    /// </summary>
    public bool ShouldAbort => Decision != OperationCheckpointDecision.Continue;
}

/// <summary>
/// The cooperative cancellation and deadline budget for one long-running, non-COM operation
/// (R9.1).
/// </summary>
/// <remarks>
/// <para>
/// <b>One budget per operation.</b> A budget records the operation's start timestamp, its
/// deadline, and the caller's cancel probe. It is created per operation, never shared or
/// static, so one operation's cancel can never abort another.
/// </para>
/// <para>
/// <b>Cancel before deadline.</b> An explicit cancel wins over an expired deadline because it
/// is the user's direct instruction; both are reported as a typed decision so the caller can
/// present the right message.
/// </para>
/// <para>
/// <b>The clock is injected and total.</b> Elapsed time comes only from
/// <see cref="TimeProvider.GetTimestamp"/> and
/// <see cref="TimeProvider.GetElapsedTime(long, long)"/>, so a test clock is the whole clock.
/// Elapsed is monotonic: a coarse or rewound timestamp source can never make the budget
/// un-expire or a checkpoint report less time than an earlier one.
/// </para>
/// <para>
/// <b>Cancel is cooperative.</b> A checkpoint observes a flag; it cannot interrupt a COM
/// call, a Skia encode, or any other blocking call already in progress.
/// </para>
/// </remarks>
public sealed class OperationBudget
{
    private readonly TimeSpan _deadline;
    private readonly TimeProvider _timeProvider;
    private readonly Func<bool>? _cancelRequested;
    private readonly long _startTimestamp;

    // The monotonic floor of every elapsed read. A private auto-property rather than a
    // field because the only reader is the Elapsed getter (IDE0032).
    private TimeSpan ElapsedFloor { get; set; }

    /// <summary>Initialises a budget for one operation.</summary>
    /// <param name="deadline">
    /// The maximum duration: any finite, strictly positive value is accepted, including
    /// <see cref="TimeSpan.MaxValue"/>.
    /// </param>
    /// <param name="timeProvider">The clock; <see cref="TimeProvider.System"/> when null.</param>
    /// <param name="cancelRequested">
    /// The caller's cancel probe, or null when the operation cannot be cancelled.
    /// </param>
    /// <exception cref="ArgumentOutOfRangeException">
    /// <paramref name="deadline"/> is zero, negative, or the infinite-timeout sentinel.
    /// </exception>
    public OperationBudget(
        TimeSpan deadline,
        TimeProvider? timeProvider = null,
        Func<bool>? cancelRequested = null)
    {
        if (deadline <= TimeSpan.Zero)
        {
            throw new ArgumentOutOfRangeException(
                nameof(deadline),
                deadline,
                "The deadline must be a finite, positive duration.");
        }

        _deadline = deadline;
        _timeProvider = timeProvider ?? TimeProvider.System;
        _cancelRequested = cancelRequested;
        _startTimestamp = _timeProvider.GetTimestamp();
    }

    /// <summary>Gets the operation's elapsed time, never less than an earlier read.</summary>
    public TimeSpan Elapsed
    {
        get
        {
            TimeSpan current = _timeProvider.GetElapsedTime(_startTimestamp, _timeProvider.GetTimestamp());
            if (current > ElapsedFloor)
            {
                ElapsedFloor = current;
            }

            return ElapsedFloor;
        }
    }

    /// <summary>Gets whether the deadline has elapsed.</summary>
    public bool IsExpired => Elapsed >= _deadline;

    /// <summary>Checks the budget at a named point in the operation.</summary>
    /// <param name="name">
    /// The checkpoint name: a non-blank, lowercase dot-separated token from the operation's
    /// closed checkpoint table. It appears in diagnostics only.
    /// </param>
    /// <returns>The typed decision and the elapsed time at this checkpoint.</returns>
    /// <exception cref="ArgumentException">
    /// <paramref name="name"/> is null, empty, or whitespace.
    /// </exception>
    public OperationCheckpointResult Checkpoint(string name)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(name);

        TimeSpan elapsed = Elapsed;
        OperationCheckpointDecision decision =
            _cancelRequested?.Invoke() == true
                ? OperationCheckpointDecision.Cancelled
                : elapsed >= _deadline
                    ? OperationCheckpointDecision.DeadlineExceeded
                    : OperationCheckpointDecision.Continue;

        return new OperationCheckpointResult(decision, name, elapsed);
    }
}
