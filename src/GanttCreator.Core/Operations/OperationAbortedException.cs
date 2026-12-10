namespace GanttCreator.Core.Operations;

/// <summary>
/// Raised when an <see cref="OperationBudget"/> checkpoint stops a long-running operation
/// (R9.1).
/// </summary>
/// <remarks>
/// <para>
/// The exception derives from <see cref="OperationCanceledException"/> so a caller that only
/// knows the framework still treats it as cancellation; the existing command error
/// translation already maps that base type to the safe cancellation message.
/// </para>
/// <para>
/// The typed constructor's message names the checkpoint, the elapsed milliseconds, and the
/// decision in invariant culture. It carries no workbook content, path, or cell value.
/// </para>
/// <para>
/// The three standard exception constructors exist because CA1032 requires them on every
/// public exception type. They carry no checkpoint context; production code uses the typed
/// constructor.
/// </para>
/// </remarks>
public sealed class OperationAbortedException : OperationCanceledException
{
    private const string _standardCancellationMessage = "The operation was cancelled.";

    /// <summary>Initialises an exception with no checkpoint context.</summary>
    public OperationAbortedException()
        : base(_standardCancellationMessage)
    {
    }

    /// <summary>Initialises an exception with a caller-supplied message and no checkpoint context.</summary>
    /// <param name="message">The message.</param>
    public OperationAbortedException(string message)
        : base(message)
    {
    }

    /// <summary>
    /// Initialises an exception with a caller-supplied message, an inner exception, and no
    /// checkpoint context.
    /// </summary>
    /// <param name="message">The message.</param>
    /// <param name="innerException">The cause.</param>
    public OperationAbortedException(string message, Exception innerException)
        : base(message, innerException)
    {
    }

    /// <summary>Initialises the exception from the checkpoint that aborted the operation.</summary>
    /// <param name="result">The aborting checkpoint result.</param>
    public OperationAbortedException(OperationCheckpointResult result)
        : base(BuildMessage(result))
    {
        Result = result;
    }

    /// <summary>
    /// Gets the checkpoint result that aborted the operation. The standard constructors carry
    /// a default cancelled result with an empty checkpoint name.
    /// </summary>
    public OperationCheckpointResult Result { get; } =
        new(OperationCheckpointDecision.Cancelled, string.Empty, TimeSpan.Zero);

    /// <summary>Gets the name of the checkpoint that aborted the operation.</summary>
    public string CheckpointName => Result.Name;

    /// <summary>Gets the operation's elapsed time at the aborting checkpoint.</summary>
    public TimeSpan Elapsed => Result.Elapsed;

    /// <summary>Gets the aborting decision.</summary>
    public OperationCheckpointDecision Decision => Result.Decision;

    private static string BuildMessage(OperationCheckpointResult result) =>
        FormattableString.Invariant(
            $"The operation stopped at checkpoint '{result.Name}' after {result.Elapsed.TotalMilliseconds} ms ({result.Decision}).");
}
