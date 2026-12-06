using GanttCreator.Core;

namespace GanttCreator.Office;

/// <summary>
/// The Gantt worksheet's protection state, exactly as the host reports it.
/// </summary>
/// <param name="ContentsProtected">
/// <c>Worksheet.ProtectContents</c>: locked cells are read-only.
/// </param>
/// <param name="ShapesProtected">
/// <c>Worksheet.ProtectDrawingObjects</c>: <c>Shape.Locked</c> is enforced. This is the flag
/// that makes shape locking real, and it is only true when <c>Protect</c> was called with
/// <c>DrawingObjects:=true</c> — the argument defaults to false, so a sheet can report itself
/// protected while every shape stays draggable.
/// </param>
/// <remarks>
/// A record rather than two separate members because the two flags are read together, from the
/// same worksheet, in the same pass; a caller that read only one of them would be able to
/// conclude "protected" while the shapes it wants to lock are not.
/// </remarks>
public sealed record WorksheetProtectionState(bool ContentsProtected, bool ShapesProtected);

/// <summary>Why a protection write could not run.</summary>
/// <remarks>
/// Typed and expected, per the error-handling convention: these are workbook conditions, not
/// faults. An unexpected COM failure is not a refusal and is reported as
/// <see cref="HostRejected"/>, because from the caller's point of view the host declined.
/// </remarks>
public enum ProtectionWriteRefusal
{
    /// <summary>The Excel application object or the active workbook is absent.</summary>
    NoActiveWorkbook = 0,

    /// <summary>The workbook holds no worksheet carrying the Gantt table.</summary>
    WorksheetMissing = 1,

    /// <summary>The host raised while applying or removing protection.</summary>
    HostRejected = 2,
}

/// <summary>The typed result of one protection write.</summary>
/// <param name="Refusal">The refusal reason, or <see langword="null"/> on success.</param>
public sealed record ProtectionWriteOutcome(ProtectionWriteRefusal? Refusal)
{
    /// <summary>Gets whether the write completed.</summary>
    public bool Succeeded => Refusal is null;

    /// <summary>Creates a successful outcome.</summary>
    /// <returns>The successful outcome.</returns>
    public static ProtectionWriteOutcome Ok() => new((ProtectionWriteRefusal?)null);

    /// <summary>Creates a refusal.</summary>
    /// <param name="refusal">The refusal reason.</param>
    /// <returns>The refusal outcome.</returns>
    public static ProtectionWriteOutcome Refused(ProtectionWriteRefusal refusal) => new(refusal);
}

/// <summary>
/// Applies and removes protection of the visible Gantt worksheet, and reads whether it is
/// protected (ADR-0055).
/// </summary>
/// <remarks>
/// <para>
/// <b>This is the one port that writes protection state, and it deliberately does not consult
/// <see cref="IWorksheetProtectionGuard"/> first.</b> The guard refuses a protected worksheet, and
/// re-applying <c>UserInterfaceOnly</c> after a reopen is only possible on a protected one, so a
/// guard-first rule here would make the guard's own recovery path unreachable. The architecture
/// gate for ADR-0008 D4 therefore treats this adapter as a declared exception rather than an
/// omission, and the exception is named in that test.
/// </para>
/// <para>
/// The contract is deliberately narrow: apply the three arguments ADR-0055 names
/// (<c>DrawingObjects</c>, <c>Contents</c>, <c>UserInterfaceOnly</c>) with no password, remove
/// protection, and read the two flags back. Policy — when to arm, when to release, and what the
/// <c>ProtectGanttSheet</c> setting means — belongs to the caller.
/// </para>
/// </remarks>
public interface IWorksheetProtectionPort
{
    /// <summary>Reads one chart's worksheet protection state.</summary>
    /// <param name="chart">The chart, or <see langword="null"/> for the workbook's first chart.</param>
    /// <returns>The state, or <see langword="null"/> when no matching worksheet can be resolved.</returns>
    WorksheetProtectionState? Read(GanttChartRef? chart = null);

    /// <summary>
    /// Protects one chart's worksheet with shape protection, content protection and
    /// interface-only restriction, and no password.
    /// </summary>
    /// <param name="repairCells">
    /// <see langword="true"/> to unlock the visible table's cells first, so the table stays editable
    /// while the sheet is protected; <see langword="false"/> to trust the state the last explicit
    /// Refresh left behind and skip that unlock.
    /// </param>
    /// <param name="chart">The chart, or <see langword="null"/> for the workbook's first chart.</param>
    /// <returns>The typed result.</returns>
    /// <remarks>
    /// <para>
    /// The host raises when protection is already applied, so a caller that wants to re-apply
    /// <c>UserInterfaceOnly</c> must <see cref="Unprotect"/> first. That policy is the caller's
    /// precisely because "already protected" is not an error and this method must not guess.
    /// </para>
    /// <para>
    /// <b>Why the unlock is separable.</b> It measured 7.3 ms median of the close's 9.7 ms (2026-11-20,
    /// 142 protects, AC power) - the single largest term left in an automatic pass - and nothing in
    /// the add-in re-locks those cells. Initialise and every explicit Refresh set them, so an
    /// automatic pass can decline the repair exactly as it declines the column classification: a user
    /// who locks a table cell gets it unlocked by the next explicit Refresh.
    /// </para>
    /// </remarks>
    ProtectionWriteOutcome Protect(bool repairCells = true, GanttChartRef? chart = null);

    /// <summary>Removes protection from one chart's worksheet.</summary>
    /// <param name="chart">The chart, or <see langword="null"/> for the workbook's first chart.</param>
    /// <returns>The typed result.</returns>
    /// <remarks>
    /// The release supplies the deterministic sentinel password
    /// (<see cref="WorksheetProtectionReleaseSentinel"/>), never <see cref="Type.Missing"/>: an
    /// omitted password makes Excel prompt on a user-protected sheet, while a supplied password is
    /// compared and refused immediately (ADR-0055).
    /// </remarks>
    ProtectionWriteOutcome Unprotect(GanttChartRef? chart = null);
}

/// <summary>
/// The one password the add-in supplies to <c>Worksheet.Unprotect</c> (ADR-0055, amended
/// 2026-12-06).
/// </summary>
/// <remarks>
/// <para>
/// <c>Type.Missing</c> makes Excel prompt for a password on a user-protected sheet: the R5.26 live
/// probe measured the release returning after 6.6 s in one run and blocking 71.4 s in another, and
/// the host does not reliably raise when the sheet stays protected. A supplied password is compared
/// instead of prompted for, so a wrong password raises <c>0x800A03EC</c> immediately (measured
/// 53 ms on 2026-12-06) while the add-in's own passwordless protection accepts it (measured 0.9 ms).
/// </para>
/// <para>
/// <b>Deterministic and namespaced on purpose.</b> It is a fixed 240-character ASCII value: within
/// Excel's 255-character password limit, far beyond any plausible user password, and stable so a
/// release is reproducible. The accepted theoretical collision is a user who deliberately sets
/// this exact string as their sheet password; the observed-release rule still requires the sheet
/// to be observably unprotected before ownership is claimed, and the add-in immediately re-protects
/// it. A user-set password is never guessed and never left unlocked.
/// </para>
/// </remarks>
internal static class WorksheetProtectionReleaseSentinel
{
    /// <summary>The namespaced prefix every sentinel value carries.</summary>
    public const string Prefix = "gantt-creator/release-sentinel/v1:";

    /// <summary>
    /// The sentinel length. Below Excel's 255-character password limit: the earlier 292-character
    /// probe raised <c>0x800A03EC</c> even on the add-in's own passwordless protection.
    /// </summary>
    public const int Length = 240;

    /// <summary>The deterministic release password: the prefix padded with <c>-</c> to <see cref="Length"/>.</summary>
    public static string Value { get; } = Prefix.PadRight(Length, '-');
}

/// <summary>
/// Proves a release from the host's observed state rather than from the absence of an exception.
/// </summary>
/// <remarks>
/// The R5.26 live gate (2026-12-06) observed <c>Worksheet.Unprotect</c> return after about 69 s
/// without raising while the sheet stayed protected, so <see cref="ProtectionWriteOutcome.Succeeded"/>
/// alone is not proof that the add-in can write. Every caller that claims ownership from a release
/// re-reads the two flags and treats any remaining protection as a host refusal.
/// </remarks>
internal static class ProtectionReleaseObservation
{
    /// <summary>Whether the host reports the sheet observably unprotected.</summary>
    /// <param name="observed">The protection state read after the release, or <see langword="null"/>.</param>
    /// <returns><see langword="true"/> only when both flags are false.</returns>
    public static bool IsReleased(WorksheetProtectionState? observed) =>
        observed is { ContentsProtected: false, ShapesProtected: false };

    /// <summary>Describes the observed state for the one diagnostic line a refusal emits.</summary>
    /// <param name="observed">The protection state read after the release, or <see langword="null"/>.</param>
    /// <returns>A short deterministic description.</returns>
    public static string Describe(WorksheetProtectionState? observed) =>
        observed is null
            ? "unreadable"
            : "contents=" + observed.ContentsProtected + " shapes=" + observed.ShapesProtected;
}

/// <summary>
/// Proves a protect from the host's observed state rather than from the absence of an exception.
/// </summary>
/// <remarks>
/// The release side already has a measured silent failure (R5.26 gate, 2026-12-06); the protect side
/// is the same class of host behaviour and must not be trusted on a non-throwing call either. One
/// predicate is shared by the live port and the reconcile's proof so the rule cannot drift into two
/// copies (review F3).
/// </remarks>
internal static class ProtectionWriteObservation
{
    /// <summary>Whether the host reports exactly the protection the write requested.</summary>
    /// <param name="observed">The protection state read after the protect, or <see langword="null"/>.</param>
    /// <param name="expectedContents">Whether <c>ProtectContents</c> was requested.</param>
    /// <param name="expectedShapes">Whether <c>ProtectDrawingObjects</c> was requested.</param>
    /// <returns><see langword="true"/> only when both observed flags equal the requested ones.</returns>
    public static bool IsObserved(
        WorksheetProtectionState? observed,
        bool expectedContents,
        bool expectedShapes) =>
        observed is { } state
        && state.ContentsProtected == expectedContents
        && state.ShapesProtected == expectedShapes;
}
