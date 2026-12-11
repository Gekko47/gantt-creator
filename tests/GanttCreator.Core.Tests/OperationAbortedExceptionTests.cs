using GanttCreator.Core.Operations;

namespace GanttCreator.Core.Tests;

/// <summary>
/// R9.1's typed abort: the checkpoint constructor carries the result, while the three CA1032
/// constructors carry a default cancelled result with no checkpoint name.
/// </summary>
public sealed class OperationAbortedExceptionTests
{
    [Fact]
    public void The_standard_constructor_carries_a_default_cancelled_result()
    {
        var exception = new OperationAbortedException();

        Assert.Equal(string.Empty, exception.CheckpointName);
        Assert.Equal(OperationCheckpointDecision.Cancelled, exception.Decision);
        Assert.Equal(TimeSpan.Zero, exception.Elapsed);
        Assert.Equal("The operation was cancelled.", exception.Message);
    }

    [Fact]
    public void The_message_constructors_carry_no_checkpoint_context()
    {
        var inner = new InvalidOperationException("cause");
        var messageOnly = new OperationAbortedException("caller message");
        var withInner = new OperationAbortedException("caller message", inner);

        Assert.Equal("caller message", messageOnly.Message);
        Assert.Equal(string.Empty, messageOnly.CheckpointName);
        Assert.Equal("caller message", withInner.Message);
        Assert.Same(inner, withInner.InnerException);
        Assert.Equal(string.Empty, withInner.CheckpointName);
    }
}
