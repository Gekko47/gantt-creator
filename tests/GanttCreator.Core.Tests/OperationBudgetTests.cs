using System.Globalization;
using GanttCreator.Core.Operations;

namespace GanttCreator.Core.Tests;

/// <summary>
/// The R9.1 cooperative budget: fake-clock checkpoint decisions, validator positives, and
/// monotonic elapsed time.
/// </summary>
/// <remarks>
/// Every read of elapsed time goes through <see cref="ManualTimeProvider"/>, so no test waits
/// on the system clock and no test needs a sleep.
/// </remarks>
public sealed class OperationBudgetTests
{
    /// <summary>A checkpoint before the deadline continues the operation.</summary>
    [Fact]
    public void Checkpoint_returns_continue_before_the_deadline()
    {
        var clock = new ManualTimeProvider();
        var budget = new OperationBudget(TimeSpan.FromMilliseconds(100), clock);

        clock.Advance(TimeSpan.FromMilliseconds(50));
        OperationCheckpointResult result = budget.Checkpoint("raster.primitives");

        Assert.Equal(OperationCheckpointDecision.Continue, result.Decision);
        Assert.False(result.ShouldAbort);
    }

    /// <summary>The deadline boundary is inclusive: exactly at it, and every moment after.</summary>
    [Fact]
    public void Checkpoint_returns_deadline_exceeded_at_and_after_the_boundary()
    {
        var clock = new ManualTimeProvider();
        var budget = new OperationBudget(TimeSpan.FromMilliseconds(100), clock);

        clock.Advance(TimeSpan.FromMilliseconds(100));
        OperationCheckpointResult atBoundary = budget.Checkpoint("png.encode.before");

        clock.Advance(TimeSpan.FromMilliseconds(1));
        OperationCheckpointResult afterBoundary = budget.Checkpoint("png.encode.after");

        Assert.Equal(OperationCheckpointDecision.DeadlineExceeded, atBoundary.Decision);
        Assert.True(atBoundary.ShouldAbort);
        Assert.Equal(OperationCheckpointDecision.DeadlineExceeded, afterBoundary.Decision);
        Assert.True(afterBoundary.ShouldAbort);
        Assert.True(budget.IsExpired);
    }

    /// <summary>An explicit cancel wins even while the deadline has not elapsed.</summary>
    [Fact]
    public void Checkpoint_returns_cancelled_before_the_deadline_when_cancel_is_requested()
    {
        var clock = new ManualTimeProvider();
        bool cancelRequested = false;
        var budget = new OperationBudget(
            TimeSpan.FromSeconds(1),
            clock,
            () => cancelRequested);

        Assert.Equal(
            OperationCheckpointDecision.Continue,
            budget.Checkpoint("raster.primitives").Decision);

        cancelRequested = true;
        OperationCheckpointResult result = budget.Checkpoint("raster.primitives");

        Assert.Equal(OperationCheckpointDecision.Cancelled, result.Decision);
        Assert.True(result.ShouldAbort);
        Assert.False(budget.IsExpired);
    }

    /// <summary>
    /// An explicit cancel wins even when the deadline has passed too: cancel is reported
    /// before the deadline, the order the guide fixes.
    /// </summary>
    [Fact]
    public void Checkpoint_prefers_cancelled_when_the_deadline_has_also_passed()
    {
        var clock = new ManualTimeProvider();
        bool cancelRequested = true;
        var budget = new OperationBudget(
            TimeSpan.FromMilliseconds(100),
            clock,
            () => cancelRequested);

        clock.Advance(TimeSpan.FromMilliseconds(150));
        OperationCheckpointResult result = budget.Checkpoint("png.write.before");

        Assert.Equal(OperationCheckpointDecision.Cancelled, result.Decision);
        Assert.True(result.ShouldAbort);
        Assert.True(budget.IsExpired);
    }

    /// <summary>The checkpoint reports the caller's name and the fake clock's elapsed time.</summary>
    [Fact]
    public void Checkpoint_reports_the_name_and_fake_clock_elapsed()
    {
        var clock = new ManualTimeProvider();
        var budget = new OperationBudget(TimeSpan.FromSeconds(1), clock);

        clock.Advance(TimeSpan.FromMilliseconds(250));
        OperationCheckpointResult result = budget.Checkpoint("png.write.temp-written");

        Assert.Equal("png.write.temp-written", result.Name);
        Assert.Equal(TimeSpan.FromMilliseconds(250), result.Elapsed);
    }

    /// <summary><see cref="OperationBudget.IsExpired"/> flips exactly at the deadline.</summary>
    [Fact]
    public void IsExpired_flips_at_the_deadline()
    {
        var clock = new ManualTimeProvider();
        var budget = new OperationBudget(TimeSpan.FromMilliseconds(100), clock);

        Assert.False(budget.IsExpired);

        clock.Advance(TimeSpan.FromMilliseconds(100));

        Assert.True(budget.IsExpired);
    }

    /// <summary>
    /// Elapsed is monotonic: a rewound timestamp source cannot un-expire the budget or make a
    /// later read smaller than an earlier one.
    /// </summary>
    [Fact]
    public void Elapsed_never_goes_backwards_when_the_test_clock_is_advanced_once()
    {
        var clock = new ManualTimeProvider();
        var budget = new OperationBudget(TimeSpan.FromSeconds(1), clock);

        clock.Advance(TimeSpan.FromMilliseconds(100));
        Assert.Equal(TimeSpan.FromMilliseconds(100), budget.Elapsed);

        clock.Rewind(TimeSpan.FromMilliseconds(25));
        Assert.Equal(TimeSpan.FromMilliseconds(100), budget.Elapsed);
    }

    /// <summary>Zero, negative, and the minimum duration are all refused with the parameter name.</summary>
    [Fact]
    public void Constructor_rejects_zero_and_negative_deadlines()
    {
        TimeSpan[] deadlines =
        [
            TimeSpan.Zero,
            TimeSpan.FromMilliseconds(-1),
            TimeSpan.FromDays(-1),
            TimeSpan.MinValue,
        ];

        foreach (TimeSpan deadline in deadlines)
        {
            ArgumentOutOfRangeException exception =
                Assert.Throws<ArgumentOutOfRangeException>(() => new OperationBudget(deadline));
            Assert.Equal("deadline", exception.ParamName);
        }
    }

    /// <summary>
    /// The refusal explains what the deadline must be: the message is part of the contract,
    /// not an empty diagnostic beside the parameter name.
    /// </summary>
    [Fact]
    public void Constructor_explains_that_the_deadline_must_be_finite_and_positive()
    {
        ArgumentOutOfRangeException exception =
            Assert.Throws<ArgumentOutOfRangeException>(() => new OperationBudget(TimeSpan.Zero));

        Assert.Equal("deadline", exception.ParamName);
        Assert.Contains("finite, positive duration", exception.Message, StringComparison.Ordinal);
    }

    /// <summary>The infinite-timeout sentinel is negative and is refused.</summary>
    [Fact]
    public void Constructor_rejects_infinite_deadline()
    {
        _ = Assert.Throws<ArgumentOutOfRangeException>(
            () => new OperationBudget(Timeout.InfiniteTimeSpan));
    }

    /// <summary>The maximum duration is finite and strictly positive, so it is accepted.</summary>
    [Fact]
    public void Constructor_accepts_the_maximum_finite_deadline()
    {
        var budget = new OperationBudget(TimeSpan.MaxValue, new ManualTimeProvider());

        Assert.False(budget.IsExpired);
    }

    /// <summary>Empty and whitespace checkpoint names are refused with the parameter name.</summary>
    [Theory]
    [InlineData("")]
    [InlineData(" ")]
    [InlineData("\t")]
    public void Checkpoint_rejects_blank_names(string name)
    {
        var budget = new OperationBudget(TimeSpan.FromSeconds(1), new ManualTimeProvider());

        ArgumentException exception = Assert.Throws<ArgumentException>(() => budget.Checkpoint(name));
        Assert.Equal("name", exception.ParamName);
    }

    /// <summary>A null checkpoint name is refused as an argument-null error.</summary>
    [Fact]
    public void Checkpoint_rejects_a_null_name()
    {
        var budget = new OperationBudget(TimeSpan.FromSeconds(1), new ManualTimeProvider());

        ArgumentNullException exception =
            Assert.Throws<ArgumentNullException>(() => budget.Checkpoint(null!));
        Assert.Equal("name", exception.ParamName);
    }

    /// <summary>
    /// The typed abort carries the full checkpoint result and formats its message in invariant
    /// culture, even when the current culture uses a comma decimal separator.
    /// </summary>
    [Fact]
    public void OperationAbortedException_carries_the_checkpoint_result_and_invariant_message()
    {
        var result = new OperationCheckpointResult(
            OperationCheckpointDecision.Cancelled,
            "raster.primitives",
            TimeSpan.FromMilliseconds(1234.5));

        CultureInfo originalCulture = CultureInfo.CurrentCulture;
        OperationAbortedException exception;
        try
        {
            CultureInfo.CurrentCulture = new CultureInfo("de-DE");
            exception = new OperationAbortedException(result);
        }
        finally
        {
            CultureInfo.CurrentCulture = originalCulture;
        }

        Assert.Equal(result, exception.Result);
        Assert.Equal("raster.primitives", exception.CheckpointName);
        Assert.Equal(TimeSpan.FromMilliseconds(1234.5), exception.Elapsed);
        Assert.Equal(OperationCheckpointDecision.Cancelled, exception.Decision);
        _ = Assert.IsAssignableFrom<OperationCanceledException>(exception);
        Assert.Equal(
            "The operation stopped at checkpoint 'raster.primitives' after 1234.5 ms (Cancelled).",
            exception.Message);
    }

    /// <summary>
    /// A manual clock: timestamps are milliseconds, elapsed is their difference, and both
    /// <see cref="Advance"/> and <see cref="Rewind"/> are explicit test actions.
    /// </summary>
    private sealed class ManualTimeProvider : TimeProvider
    {
        private DateTimeOffset _utcNow = new(2026, 12, 10, 10, 0, 0, TimeSpan.Zero);
        private long _timestamp;

        /// <inheritdoc />
        public override DateTimeOffset GetUtcNow() => _utcNow;

        /// <inheritdoc />
        public override long GetTimestamp() => _timestamp;

        /// <summary>
        /// Gets the timestamp frequency. One thousand units per second makes each timestamp
        /// unit exactly one millisecond, so the base two-argument elapsed-time calculation is
        /// exact and total under this clock.
        /// </summary>
        public override long TimestampFrequency => 1000;

        /// <summary>Moves the clock forward.</summary>
        /// <param name="duration">The amount to advance.</param>
        public void Advance(TimeSpan duration)
        {
            _timestamp += (long)duration.TotalMilliseconds;
            _utcNow += duration;
        }

        /// <summary>Moves the clock backward, simulating a non-monotonic timestamp source.</summary>
        /// <param name="duration">The amount to rewind.</param>
        public void Rewind(TimeSpan duration)
        {
            _timestamp -= (long)duration.TotalMilliseconds;
            _utcNow -= duration;
        }
    }
}
