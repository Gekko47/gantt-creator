using GanttCreator.Core;
using GanttCreator.Core.Operations;

namespace GanttCreator.Raster.Tests;

/// <summary>
/// Acceptance pins for the R8.6 atomic writer: success paths create or replace
/// the target with verified bytes, and every injected failure leaves no partial
/// target, no temporary residue, and one typed refusal with a distinct message
/// and technical record.
/// </summary>
public class AtomicPngFileWriterTests
{
    private static readonly PixelDimensions _dimensions = new(60, 40);

    [Fact]
    public void A_successful_write_creates_the_target_with_the_exact_bytes()
    {
        using TestTempDirectory directory = new();
        PngExportBytes png = PngTestSupport.Encode(_dimensions);
        string target = directory.File("export.png");

        PngWriteOutcome outcome = AtomicPngFileWriter.Write(png, target);

        Assert.True(outcome.Succeeded);
        Assert.Null(outcome.Refusal);
        Assert.False(string.IsNullOrWhiteSpace(outcome.ActionableMessage));
        Assert.False(string.IsNullOrWhiteSpace(outcome.TechnicalRecord));
        Assert.Equal(png.Bytes.ToArray(), File.ReadAllBytes(target));
        Assert.True(PngFileValidator.Validate(target, _dimensions).IsValid);
        Assert.Empty(Directory.GetFiles(directory.Path, "*.tmp"));
    }

    [Fact]
    public void Technical_records_carry_no_path_or_filename()
    {
        using TestTempDirectory directory = new();
        PngExportBytes png = PngTestSupport.Encode(_dimensions);
        string target = directory.File("Confidential Claimant Report.png");

        PngWriteOutcome success = AtomicPngFileWriter.Write(png, target);
        Assert.True(success.Succeeded);
        Assert.DoesNotContain("path=", success.TechnicalRecord, StringComparison.Ordinal);
        Assert.DoesNotContain("Confidential", success.TechnicalRecord, StringComparison.Ordinal);
        Assert.DoesNotContain("Claimant", success.TechnicalRecord, StringComparison.Ordinal);
        Assert.DoesNotContain(directory.Path, success.TechnicalRecord, StringComparison.Ordinal);

        PngWriteOutcome failure = AtomicPngFileWriter.Write(png, target, new FailingWriteSeam(10));
        Assert.False(failure.Succeeded);
        Assert.DoesNotContain("path=", failure.TechnicalRecord, StringComparison.Ordinal);
        Assert.DoesNotContain("Confidential", failure.TechnicalRecord, StringComparison.Ordinal);
        Assert.DoesNotContain(directory.Path, failure.TechnicalRecord, StringComparison.Ordinal);
    }

    [Fact]
    public void A_successful_write_replaces_an_existing_target_atomically()
    {
        using TestTempDirectory directory = new();
        PngExportBytes png = PngTestSupport.Encode(_dimensions);
        string target = directory.File("export.png");
        File.WriteAllBytes(target, [9, 9, 9, 9]);

        PngWriteOutcome outcome = AtomicPngFileWriter.Write(png, target);

        Assert.True(outcome.Succeeded);
        Assert.Equal(png.Bytes.ToArray(), File.ReadAllBytes(target));
        Assert.Single(Directory.GetFiles(directory.Path));
        Assert.Empty(Directory.GetFiles(directory.Path, "*.tmp"));
    }

    [Fact]
    public void A_mid_write_failure_leaves_no_target_and_cleans_the_temp()
    {
        using TestTempDirectory directory = new();
        PngExportBytes png = PngTestSupport.Encode(_dimensions);
        string target = directory.File("export.png");

        PngWriteOutcome outcome = AtomicPngFileWriter.Write(png, target, new FailingWriteSeam(10));

        Assert.False(outcome.Succeeded);
        Assert.Equal(PngWriteRefusal.WriteFailed, outcome.Refusal);
        Assert.Contains("storage error", outcome.ActionableMessage, StringComparison.Ordinal);
        Assert.False(string.IsNullOrWhiteSpace(outcome.TechnicalRecord));
        Assert.False(File.Exists(target));
        Assert.Empty(Directory.GetFiles(directory.Path, "*.tmp"));
    }

    [Fact]
    public void A_locked_target_is_refused_as_locked_and_left_unchanged()
    {
        using TestTempDirectory directory = new();
        PngExportBytes png = PngTestSupport.Encode(_dimensions);
        string target = directory.File("locked.png");
        byte[] original = [1, 2, 3, 4];
        File.WriteAllBytes(target, original);

        PngWriteOutcome outcome;
        using (FileStream hold = new(target, FileMode.Open, FileAccess.ReadWrite, FileShare.None))
        {
            outcome = AtomicPngFileWriter.Write(png, target);
        }

        Assert.False(outcome.Succeeded);
        Assert.Equal(PngWriteRefusal.LockedTarget, outcome.Refusal);
        Assert.Contains("open in another program", outcome.ActionableMessage, StringComparison.Ordinal);
        Assert.False(string.IsNullOrWhiteSpace(outcome.TechnicalRecord));
        Assert.Equal(original, File.ReadAllBytes(target));
        Assert.Empty(Directory.GetFiles(directory.Path, "*.tmp"));
    }

    [Fact]
    public void A_read_only_target_is_refused_as_unwritable_and_left_unchanged()
    {
        using TestTempDirectory directory = new();
        PngExportBytes png = PngTestSupport.Encode(_dimensions);
        string target = directory.File("readonly.png");
        byte[] original = [5, 6, 7];
        File.WriteAllBytes(target, original);

        PngWriteOutcome outcome;
        File.SetAttributes(target, FileAttributes.ReadOnly);
        try
        {
            outcome = AtomicPngFileWriter.Write(png, target);
        }
        finally
        {
            File.SetAttributes(target, FileAttributes.Normal);
        }

        Assert.False(outcome.Succeeded);
        Assert.Equal(PngWriteRefusal.UnwritablePath, outcome.Refusal);
        Assert.Contains("not writable", outcome.ActionableMessage, StringComparison.Ordinal);
        Assert.False(string.IsNullOrWhiteSpace(outcome.TechnicalRecord));
        Assert.Equal(original, File.ReadAllBytes(target));
        Assert.Empty(Directory.GetFiles(directory.Path, "*.tmp"));
    }

    [Fact]
    public void A_parent_that_is_a_file_is_refused_as_unwritable()
    {
        using TestTempDirectory directory = new();
        PngExportBytes png = PngTestSupport.Encode(_dimensions);
        string blocker = directory.File("notadir");
        File.WriteAllBytes(blocker, [1]);
        string target = Path.Combine(blocker, "export.png");

        PngWriteOutcome outcome = AtomicPngFileWriter.Write(png, target);

        Assert.False(outcome.Succeeded);
        Assert.Equal(PngWriteRefusal.UnwritablePath, outcome.Refusal);
        Assert.Contains("not writable", outcome.ActionableMessage, StringComparison.Ordinal);
    }

    [Fact]
    public void An_invalid_path_is_refused_as_unwritable()
    {
        using TestTempDirectory directory = new();
        PngExportBytes png = PngTestSupport.Encode(_dimensions);

        PngWriteOutcome outcome = AtomicPngFileWriter.Write(png, "bad\0name.png");

        Assert.False(outcome.Succeeded);
        Assert.Equal(PngWriteRefusal.UnwritablePath, outcome.Refusal);
        Assert.False(string.IsNullOrWhiteSpace(outcome.TechnicalRecord));
        Assert.Empty(Directory.GetFiles(directory.Path));
    }

    [Fact]
    public void Validator_rejecting_bytes_leave_no_target_and_clean_the_temp()
    {
        using TestTempDirectory directory = new();
        PngExportBytes valid = PngTestSupport.Encode(_dimensions);
        PngExportBytes corrupt = new(
            PngTestSupport.SetDensity(valid.Bytes.ToArray(), 3780, 3780, 1),
            valid.Dimensions);
        string target = directory.File("corrupt.png");

        PngWriteOutcome outcome = AtomicPngFileWriter.Write(corrupt, target);

        Assert.False(outcome.Succeeded);
        Assert.Equal(PngWriteRefusal.ValidationFailed, outcome.Refusal);
        Assert.Contains("failed verification", outcome.ActionableMessage, StringComparison.Ordinal);
        Assert.False(string.IsNullOrWhiteSpace(outcome.TechnicalRecord));
        Assert.False(File.Exists(target));
        Assert.Empty(Directory.GetFiles(directory.Path, "*.tmp"));
    }

    [Fact]
    public void A_temp_delete_failure_does_not_replace_the_typed_refusal()
    {
        // Review finding 3: the cleanup delete used to run unguarded in `finally`,
        // so a locked temporary file threw out of the method and replaced the
        // ValidationFailed refusal the caller was being handed.
        using TestTempDirectory directory = new();
        PngExportBytes valid = PngTestSupport.Encode(_dimensions);
        PngExportBytes corrupt = new(
            PngTestSupport.SetDensity(valid.Bytes.ToArray(), 3780, 3780, 1),
            valid.Dimensions);
        string target = directory.File("corrupt.png");

        PngWriteOutcome outcome = AtomicPngFileWriter.Write(
            corrupt,
            target,
            new DeleteFailingSeam());

        Assert.False(outcome.Succeeded);
        Assert.Equal(PngWriteRefusal.ValidationFailed, outcome.Refusal);
        Assert.Contains("failed verification", outcome.ActionableMessage, StringComparison.Ordinal);
        Assert.False(File.Exists(target));
    }

    [Fact]
    public void A_temp_delete_failure_does_not_replace_a_successful_write()
    {
        // The same guard must not turn a completed export into a failure.
        using TestTempDirectory directory = new();
        PngExportBytes png = PngTestSupport.Encode(_dimensions);
        string target = directory.File("export.png");

        PngWriteOutcome outcome = AtomicPngFileWriter.Write(png, target, new DeleteFailingSeam());

        Assert.True(outcome.Succeeded);
        Assert.Null(outcome.Refusal);
        Assert.Equal(png.Bytes.ToArray(), File.ReadAllBytes(target));
    }

    [Fact]
    public void Contract_faults_are_rejected()
    {
        PngExportBytes png = PngTestSupport.Encode(_dimensions);
        PngExportBytes empty = new(ReadOnlyMemory<byte>.Empty, _dimensions);

        Assert.Throws<ArgumentNullException>(() => AtomicPngFileWriter.Write(null!, "export.png"));
        Assert.Throws<ArgumentNullException>(() => AtomicPngFileWriter.Write(png, null!));
        Assert.Throws<ArgumentException>(() => AtomicPngFileWriter.Write(png, "   "));
        Assert.Throws<ArgumentException>(() => AtomicPngFileWriter.Write(empty, "export.png"));
    }

    [Fact]
    public void A_cancel_at_the_before_checkpoint_leaves_an_existing_target_unchanged_and_no_temp()
    {
        using TestTempDirectory directory = new();
        PngExportBytes png = PngTestSupport.Encode(_dimensions);
        string target = directory.File("export.png");
        byte[] original = [1, 2, 3, 4];
        File.WriteAllBytes(target, original);

        PngWriteOutcome outcome = AtomicPngFileWriter.Write(
            png,
            target,
            budget: CancellingBudget());

        Assert.False(outcome.Succeeded);
        Assert.Equal(PngWriteRefusal.Cancelled, outcome.Refusal);
        Assert.Contains("cancelled", outcome.ActionableMessage, StringComparison.Ordinal);
        Assert.Contains("png.write.before", outcome.TechnicalRecord, StringComparison.Ordinal);
        Assert.Equal(original, File.ReadAllBytes(target));
        Assert.Empty(Directory.GetFiles(directory.Path, "*.tmp"));
    }

    [Fact]
    public void A_cancel_after_the_temp_is_written_deletes_the_temp_and_leaves_the_target()
    {
        using TestTempDirectory directory = new();
        PngExportBytes png = PngTestSupport.Encode(_dimensions);
        string target = directory.File("export.png");
        byte[] original = [5, 6, 7];
        File.WriteAllBytes(target, original);
        int checkpoints = 0;
        OperationBudget budget = new(
            TimeSpan.FromMinutes(1),
            cancelRequested: () => ++checkpoints >= 2);

        PngWriteOutcome outcome = AtomicPngFileWriter.Write(png, target, budget: budget);

        Assert.False(outcome.Succeeded);
        Assert.Equal(PngWriteRefusal.Cancelled, outcome.Refusal);
        Assert.Contains("png.write.temp-written", outcome.TechnicalRecord, StringComparison.Ordinal);
        Assert.Equal(original, File.ReadAllBytes(target));
        Assert.Empty(Directory.GetFiles(directory.Path, "*.tmp"));
    }

    [Fact]
    public void A_cancel_after_validation_still_leaves_the_target_untouched()
    {
        using TestTempDirectory directory = new();
        PngExportBytes png = PngTestSupport.Encode(_dimensions);
        string target = directory.File("export.png");
        byte[] original = [8, 9, 10];
        File.WriteAllBytes(target, original);
        int checkpoints = 0;
        OperationBudget budget = new(
            TimeSpan.FromMinutes(1),
            cancelRequested: () => ++checkpoints >= 3);

        PngWriteOutcome outcome = AtomicPngFileWriter.Write(png, target, budget: budget);

        Assert.False(outcome.Succeeded);
        Assert.Equal(PngWriteRefusal.Cancelled, outcome.Refusal);
        Assert.Contains("png.write.validated", outcome.TechnicalRecord, StringComparison.Ordinal);
        Assert.Equal(original, File.ReadAllBytes(target));
        Assert.Empty(Directory.GetFiles(directory.Path, "*.tmp"));
    }

    [Fact]
    public void A_deadline_before_replace_leaves_the_target_unchanged()
    {
        using TestTempDirectory directory = new();
        PngExportBytes png = PngTestSupport.Encode(_dimensions);
        string target = directory.File("export.png");
        byte[] original = [11, 12, 13];
        File.WriteAllBytes(target, original);
        OperationBudget budget = new(
            TimeSpan.FromSeconds(1),
            new SequenceTimeProvider([0, 0, 0, 0, 2_000]));

        PngWriteOutcome outcome = AtomicPngFileWriter.Write(png, target, budget: budget);

        Assert.False(outcome.Succeeded);
        Assert.Equal(PngWriteRefusal.DeadlineExceeded, outcome.Refusal);
        Assert.Contains("png.write.before-replace", outcome.TechnicalRecord, StringComparison.Ordinal);
        Assert.Equal(original, File.ReadAllBytes(target));
        Assert.Empty(Directory.GetFiles(directory.Path, "*.tmp"));
    }

    [Theory]
    [InlineData(PngWriteRefusal.Cancelled)]
    [InlineData(PngWriteRefusal.DeadlineExceeded)]
    public void Every_new_refusal_has_a_positive_control(PngWriteRefusal expectedRefusal)
    {
        using TestTempDirectory directory = new();
        PngExportBytes png = PngTestSupport.Encode(_dimensions);
        string target = directory.File("export.png");
        byte[] original = [14, 15, 16];
        File.WriteAllBytes(target, original);
        OperationBudget budget = expectedRefusal == PngWriteRefusal.Cancelled
            ? CancellingBudget()
            : new OperationBudget(TimeSpan.FromSeconds(1), new SequenceTimeProvider([0, 2_000]));

        PngWriteOutcome outcome = AtomicPngFileWriter.Write(png, target, budget: budget);

        Assert.False(outcome.Succeeded);
        Assert.Equal(expectedRefusal, outcome.Refusal);
        Assert.False(string.IsNullOrWhiteSpace(outcome.ActionableMessage));
        Assert.False(string.IsNullOrWhiteSpace(outcome.TechnicalRecord));
        Assert.Equal(original, File.ReadAllBytes(target));
        Assert.Empty(Directory.GetFiles(directory.Path, "*.tmp"));
    }

    /// <summary>CR07a: a temp-delete failure after a successful write is a secondary
    /// outcome; the primary success stands and no path is reported.</summary>
    [Fact]
    public void A_temp_delete_failure_after_success_is_reported_without_replacing_it()
    {
        using TestTempDirectory directory = new();
        PngExportBytes png = PngTestSupport.Encode(_dimensions);
        string target = directory.File("export.png");

        PngWriteOutcome outcome = AtomicPngFileWriter.Write(png, target, new DeleteFailingSeam());

        Assert.True(outcome.Succeeded);
        Assert.Null(outcome.Refusal);
        Assert.Equal("IOException", outcome.CleanupFailure);
        Assert.Contains("cleanup-failed exception=IOException", outcome.TechnicalRecord, StringComparison.Ordinal);
        Assert.DoesNotContain(directory.Path, outcome.TechnicalRecord, StringComparison.Ordinal);
        Assert.Equal(png.Bytes.ToArray(), File.ReadAllBytes(target));
    }

    /// <summary>CR07a: a temp-delete failure after a refused write preserves the primary
    /// refusal and still reports the cleanup failure.</summary>
    [Fact]
    public void A_temp_delete_failure_after_a_refusal_preserves_the_primary_outcome()
    {
        using TestTempDirectory directory = new();
        PngExportBytes png = PngTestSupport.Encode(_dimensions);
        string target = directory.File("export.png");
        int checkpointCalls = 0;
        OperationBudget budget = new(
            TimeSpan.FromMinutes(1),
            cancelRequested: () => Interlocked.Increment(ref checkpointCalls) > 1);

        PngWriteOutcome outcome = AtomicPngFileWriter.Write(png, target, new DeleteFailingSeam(), budget);

        Assert.False(outcome.Succeeded);
        Assert.Equal(PngWriteRefusal.Cancelled, outcome.Refusal);
        Assert.Equal("IOException", outcome.CleanupFailure);
        Assert.Contains("cleanup-failed exception=IOException", outcome.TechnicalRecord, StringComparison.Ordinal);
        Assert.False(File.Exists(target));
    }

    private static OperationBudget CancellingBudget() =>
        new(TimeSpan.FromMinutes(1), cancelRequested: static () => true);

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

    private sealed class DeleteFailingSeam : PngWriteSeam
    {
        public override void DeleteTemp(string tempPath) =>
            throw new IOException("The temporary file is locked.");
    }

    private sealed class FailingWriteSeam : PngWriteSeam
    {
        private readonly int _failAfterBytes;

        public FailingWriteSeam(int failAfterBytes) => _failAfterBytes = failAfterBytes;

        public override Stream CreateTempStream(string path) =>
            new FailingStream(base.CreateTempStream(path), _failAfterBytes);
    }

    private sealed class FailingStream : Stream
    {
        private readonly Stream _inner;
        private readonly int _failAfterBytes;
        private int _written;

        public FailingStream(Stream inner, int failAfterBytes)
        {
            _inner = inner;
            _failAfterBytes = failAfterBytes;
        }

        public override bool CanRead => false;

        public override bool CanSeek => false;

        public override bool CanWrite => true;

        public override long Length => _inner.Length;

        public override long Position
        {
            get => _inner.Position;
            set => throw new NotSupportedException();
        }

        public override void Flush() => _inner.Flush();

        public override int Read(byte[] buffer, int offset, int count) => throw new NotSupportedException();

        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();

        public override void SetLength(long value) => throw new NotSupportedException();

        public override void Write(byte[] buffer, int offset, int count)
        {
            ThrowWhenFull(count);
            _inner.Write(buffer, offset, count);
        }

        public override void Write(ReadOnlySpan<byte> buffer)
        {
            ThrowWhenFull(buffer.Length);
            _inner.Write(buffer);
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                _inner.Dispose();
            }

            base.Dispose(disposing);
        }

        private void ThrowWhenFull(int count)
        {
            if (_written + count > _failAfterBytes)
            {
                throw new IOException("The disk is full.");
            }

            _written += count;
        }
    }
}
