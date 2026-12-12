using System.Globalization;
using GanttCreator.Core.Operations;

namespace GanttCreator.Raster;

/// <summary>
/// Writes encoded PNG bytes through a same-directory temporary file, verifies
/// the written bytes, and atomically replaces the target only after the
/// verification passes.
/// </summary>
/// <remarks>
/// <para>
/// The sequence is the work item's D1 decision: create an exclusively-named
/// temporary file beside the target, write and flush it, re-open and verify it
/// from disk, then atomically replace the target. Invalid bytes never reach the
/// target path, and every failure arm removes the temporary file.
/// </para>
/// <para>
/// Operational failures return typed <see cref="PngWriteOutcome"/> values; a
/// contract fault (null or empty arguments) throws. The command boundary owns
/// logging and user-message presentation.
/// </para>
/// </remarks>
public static class AtomicPngFileWriter
{
    private const int _sharingViolation = unchecked((int)0x80070020);
    private const int _lockViolation = unchecked((int)0x80070021);
    private const string _beforeCheckpoint = "png.write.before";
    private const string _tempWrittenCheckpoint = "png.write.temp-written";
    private const string _validatedCheckpoint = "png.write.validated";
    private const string _beforeReplaceCheckpoint = "png.write.before-replace";

    /// <summary>Writes <paramref name="png"/> to <paramref name="targetPath"/> atomically and verifies it.</summary>
    /// <param name="png">The encoded bytes and their declared dimensions.</param>
    /// <param name="targetPath">The user-chosen target path.</param>
    /// <param name="seam">The file-system seam; null selects the real operations.</param>
    /// <param name="budget">
    /// The optional cancellation/deadline budget; an abort returns a typed refusal and
    /// never leaves a partial target or a temporary file.
    /// </param>
    /// <returns>A success outcome, or one typed refusal with message and record.</returns>
    /// <exception cref="ArgumentNullException">Thrown when <paramref name="png"/> or <paramref name="targetPath"/> is null.</exception>
    /// <exception cref="ArgumentException">Thrown when the path is empty or whitespace, or the bytes are empty.</exception>
    public static PngWriteOutcome Write(
        PngExportBytes png,
        string targetPath,
        PngWriteSeam? seam = null,
        OperationBudget? budget = null)
    {
        ArgumentNullException.ThrowIfNull(png);
        ArgumentNullException.ThrowIfNull(targetPath);
        if (string.IsNullOrWhiteSpace(targetPath))
        {
            throw new ArgumentException("The target path must not be empty.", nameof(targetPath));
        }

        if (png.Bytes.IsEmpty)
        {
            throw new ArgumentException("The encoded PNG bytes must not be empty.", nameof(png));
        }

        seam ??= new PngWriteSeam();

        PngWriteOutcome outcome = WriteCore(png, targetPath, seam, budget, out string? cleanupFailure);
        return cleanupFailure is null
            ? outcome
            : outcome with
            {
                CleanupFailure = cleanupFailure,
                TechnicalRecord = outcome.TechnicalRecord + $" cleanup-failed exception={cleanupFailure}",
            };
    }

    private static PngWriteOutcome WriteCore(
        PngExportBytes png,
        string targetPath,
        PngWriteSeam seam,
        OperationBudget? budget,
        out string? cleanupFailure)
    {
        cleanupFailure = null;

        if (AbortIfRequested(budget, _beforeCheckpoint) is { } beforeAbort)
        {
            return beforeAbort;
        }

        string fullTarget;
        try
        {
            fullTarget = Path.GetFullPath(targetPath);
        }
        catch (ArgumentException ex)
        {
            return UnwritablePath(ex);
        }
        catch (NotSupportedException ex)
        {
            return UnwritablePath(ex);
        }
        catch (IOException ex)
        {
            return UnwritablePath(ex);
        }

        string? directory = Path.GetDirectoryName(fullTarget);
        if (string.IsNullOrEmpty(directory))
        {
            return new PngWriteOutcome(
                false,
                PngWriteRefusal.UnwritablePath,
                "The PNG could not be written because the selected path has no directory.",
                Record("path", "no-directory"));
        }

        string tempPath = Path.Combine(
            directory,
            Path.GetFileName(fullTarget) + "." + Path.GetRandomFileName() + ".tmp");
        bool tempCreated = false;
        try
        {
            using (Stream stream = seam.CreateTempStream(tempPath))
            {
                tempCreated = true;
                stream.Write(png.Bytes.Span);
                stream.Flush();
                if (stream is FileStream fileStream)
                {
                    fileStream.Flush(true);
                }
            }

            if (AbortIfRequested(budget, _tempWrittenCheckpoint) is { } tempAbort)
            {
                return tempAbort;
            }

            PngValidationResult validation = PngFileValidator.Validate(tempPath, png.Dimensions);
            if (!validation.IsValid)
            {
                return new PngWriteOutcome(
                    false,
                    PngWriteRefusal.ValidationFailed,
                    "The PNG was written but failed verification, so it was not saved. Try exporting again.",
                    Record("validate", validation.Failure));
            }

            if (AbortIfRequested(budget, _validatedCheckpoint) is { } validatedAbort)
            {
                return validatedAbort;
            }

            if (AbortIfRequested(budget, _beforeReplaceCheckpoint) is { } replaceAbort)
            {
                return replaceAbort;
            }

            seam.ReplaceTarget(tempPath, fullTarget);
            return new PngWriteOutcome(
                true,
                null,
                $"Saved {fullTarget} ({png.Dimensions.PixelWidth} x {png.Dimensions.PixelHeight} px at 300 DPI).",
                string.Create(
                    CultureInfo.InvariantCulture,
                    $"png-write stage=complete width={png.Dimensions.PixelWidth} height={png.Dimensions.PixelHeight} bytes={png.Bytes.Length}"));
        }
        catch (UnauthorizedAccessException ex)
        {
            return UnwritablePath(ex);
        }
        catch (DirectoryNotFoundException ex)
        {
            return UnwritablePath(ex);
        }
        catch (PathTooLongException ex)
        {
            return UnwritablePath(ex);
        }
        catch (NotSupportedException ex)
        {
            return UnwritablePath(ex);
        }
        catch (ArgumentException ex)
        {
            return UnwritablePath(ex);
        }
        catch (IOException ex) when (IsSharingViolation(ex))
        {
            return new PngWriteOutcome(
                false,
                PngWriteRefusal.LockedTarget,
                "The PNG could not be written because the file is open in another program. Close it and try again.",
                Record("replace", ex));
        }
        catch (IOException ex)
        {
            return new PngWriteOutcome(
                false,
                PngWriteRefusal.WriteFailed,
                "The PNG could not be written because of a storage error.",
                Record("write", ex));
        }
        finally
        {
            // Cleanup must never replace the outcome above: a deletion failure is
            // captured as a secondary outcome and the typed return stands (CR07a).
            if (tempCreated)
            {
                cleanupFailure = DeleteTempCapturing(seam, tempPath);
            }
        }
    }

    /// <summary>
    /// Deletes the temporary file, capturing any deletion failure as the exception
    /// type name. A cleanup failure must never replace the outcome the caller is
    /// being handed, and no path is ever reported.
    /// </summary>
    /// <param name="seam">The file-system seam.</param>
    /// <param name="tempPath">The temporary file to remove.</param>
    /// <returns>The failure's exception type name, or null when deletion succeeded.</returns>
    private static string? DeleteTempCapturing(PngWriteSeam seam, string tempPath)
    {
        try
        {
            seam.DeleteTemp(tempPath);
            return null;
        }
        catch (IOException ex)
        {
            // The file is locked, gone, or the directory was removed.
            return ex.GetType().Name;
        }
        catch (UnauthorizedAccessException ex)
        {
            // The caller has no delete permission on the temporary file.
            return ex.GetType().Name;
        }
        catch (ArgumentException ex)
        {
            // The path became invalid.
            return ex.GetType().Name;
        }
        catch (NotSupportedException ex)
        {
            // The path form is no longer supported.
            return ex.GetType().Name;
        }
    }

    private static bool IsSharingViolation(IOException exception) =>
        exception.HResult is _sharingViolation or _lockViolation;

    private static PngWriteOutcome? AbortIfRequested(
        OperationBudget? budget,
        string checkpointName)
    {
        if (budget is null)
        {
            return null;
        }

        OperationCheckpointResult checkpoint = budget.Checkpoint(checkpointName);
        return checkpoint.ShouldAbort ? Aborted(checkpoint) : null;
    }

    private static PngWriteOutcome Aborted(OperationCheckpointResult checkpoint)
    {
        string detail = checkpoint.Decision == OperationCheckpointDecision.Cancelled
            ? "cancelled"
            : "deadline-exceeded";

        return checkpoint.Decision == OperationCheckpointDecision.Cancelled
            ? new PngWriteOutcome(
                false,
                PngWriteRefusal.Cancelled,
                "The export was cancelled before the file was saved.",
                Record(checkpoint.Name, detail))
            : new PngWriteOutcome(
                false,
                PngWriteRefusal.DeadlineExceeded,
                "The export took too long and stopped before the file was saved.",
                Record(checkpoint.Name, detail));
    }

    private static PngWriteOutcome UnwritablePath(Exception exception) =>
        new(
            false,
            PngWriteRefusal.UnwritablePath,
            "The PNG could not be written because the selected location is not writable.",
            Record("write", exception));

    private static string Record(string stage, string detail) =>
        string.Create(
            CultureInfo.InvariantCulture,
            $"png-write stage={stage} detail={detail}");

    private static string Record(string stage, Exception exception) =>
        string.Create(
            CultureInfo.InvariantCulture,
            $"png-write stage={stage} exception={exception.GetType().Name} hresult=0x{exception.HResult:X8}");
}
