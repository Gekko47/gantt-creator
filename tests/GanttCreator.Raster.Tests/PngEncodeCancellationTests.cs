using GanttCreator.Core;
using GanttCreator.Core.Operations;

namespace GanttCreator.Raster.Tests;

/// <summary>
/// R9.1 acceptance pins for the encoder checkpoints: an abort before or after
/// the Skia encode returns no bytes, and the checkpoint name proves which side
/// of the encode stopped the operation.
/// </summary>
public class PngEncodeCancellationTests
{
    private static readonly PixelDimensions _dimensions = new(60, 40);

    [Fact]
    public void A_cancel_before_encode_never_calls_the_encoder()
    {
        using RasterRenderResult result = PngTestSupport.RenderRect(_dimensions);
        OperationBudget budget = new(TimeSpan.FromMinutes(1), cancelRequested: static () => true);

        OperationAbortedException exception = Assert.Throws<OperationAbortedException>(
            () => PngExportEncoder.Encode(result, budget));

        Assert.Equal(OperationCheckpointDecision.Cancelled, exception.Decision);
        Assert.Equal("png.encode.before", exception.CheckpointName);
    }

    [Fact]
    public void A_deadline_after_encode_returns_no_bytes_and_leaves_nothing_to_write()
    {
        using RasterRenderResult result = PngTestSupport.RenderRect(_dimensions);
        SequenceTimeProvider clock = new([0, 0, 2_000]);
        OperationBudget budget = new(TimeSpan.FromSeconds(1), clock);

        OperationAbortedException exception = Assert.Throws<OperationAbortedException>(
            () => PngExportEncoder.Encode(result, budget));

        Assert.Equal(OperationCheckpointDecision.DeadlineExceeded, exception.Decision);
        Assert.Equal("png.encode.after", exception.CheckpointName);
    }

    /// <summary>
    /// A clock whose timestamp reads are scripted in call order. The budget
    /// constructor consumes the first value, then each checkpoint consumes one
    /// more; the final value repeats. One thousand ticks per second makes each
    /// tick exactly one millisecond.
    /// </summary>
    private sealed class SequenceTimeProvider : TimeProvider
    {
        private readonly long[] _timestamps;
        private int _index;

        public SequenceTimeProvider(long[] timestamps) => _timestamps = timestamps;

        public override long TimestampFrequency => 1_000;

        public override long GetTimestamp() =>
            _index < _timestamps.Length ? _timestamps[_index++] : _timestamps[^1];
    }
}
