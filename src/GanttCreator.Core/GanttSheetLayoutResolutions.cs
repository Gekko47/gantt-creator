namespace GanttCreator.Core;

/// <summary>Why a measured table body could not yield a reserved bottom padding row.</summary>
public enum BottomPaddingRefusalReason
{
    /// <summary>No reason; the row resolved.</summary>
    None = 0,

    /// <summary>The body's first or last worksheet row was not a positive index.</summary>
    NonPositiveRowIndex = 1,

    /// <summary>The body's last row precedes its first, so the span is not a body.</summary>
    InvertedBodySpan = 2,

    /// <summary>
    /// The row below the body is not the row the caller measured, so the add-in
    /// would be writing to a row it does not own.
    /// </summary>
    PaddingRowNotContiguous = 3,

    /// <summary>
    /// The reserved padding row carries content, so it is a user row rather than
    /// the chart's bottom margin.
    /// </summary>
    PaddingRowOccupied = 4,
}

/// <summary>
/// The measured outcome of resolving the reserved bottom padding row
/// (ADR-0035 D2).
/// </summary>
/// <param name="Succeeded">Whether the row was resolved and verified.</param>
/// <param name="Row">The padding row, or <see langword="null"/> on refusal.</param>
/// <param name="Refusal">The typed refusal reason on refusal.</param>
public sealed record BottomPaddingResolution(
    bool Succeeded,
    int? Row,
    BottomPaddingRefusalReason? Refusal)
{
    /// <summary>Creates a successful resolution.</summary>
    /// <param name="row">The verified padding row.</param>
    /// <returns>A successful outcome.</returns>
    public static BottomPaddingResolution Ok(int row) => new(true, row, null);

    /// <summary>Creates a refusal.</summary>
    /// <param name="refusal">The refusal reason.</param>
    /// <returns>The refusal.</returns>
    public static BottomPaddingResolution Refused(BottomPaddingRefusalReason refusal) => new(false, null, refusal);
}

/// <summary>Why the reserved anchor row could not be resolved (ADR-0038 D6).</summary>
/// <remarks>
/// Deliberately a separate type from <see cref="BottomPaddingRefusalReason"/> rather
/// than two more members of it: the two rows fail for different workbook states and a
/// diagnostic that cannot name which row is wrong is a diagnostic the user cannot act
/// on.
/// </remarks>
public enum AnchorRowRefusalReason
{
    /// <summary>No reason; the row resolved.</summary>
    None = 0,

    /// <summary>The body's first or last worksheet row was not a positive index.</summary>
    NonPositiveRowIndex = 1,

    /// <summary>The body's last row precedes its first, so the span is not a body.</summary>
    InvertedBodySpan = 2,

    /// <summary>
    /// The row directly below the body is not the row the caller measured, so the
    /// add-in would be writing to a row it does not own.
    /// </summary>
    AnchorRowNotContiguous = 3,

    /// <summary>
    /// The reserved anchor row carries content, so it is a user row rather than the
    /// plot's bottom anchor.
    /// </summary>
    AnchorRowOccupied = 4,
}

/// <summary>
/// The measured outcome of resolving the reserved anchor row (ADR-0038 D6).
/// </summary>
/// <param name="Succeeded">Whether the row was resolved and verified.</param>
/// <param name="Row">The anchor row, or <see langword="null"/> on refusal.</param>
/// <param name="Refusal">The typed refusal reason on refusal.</param>
public sealed record AnchorRowResolution(
    bool Succeeded,
    int? Row,
    AnchorRowRefusalReason? Refusal)
{
    /// <summary>Creates a successful resolution.</summary>
    /// <param name="row">The verified anchor row.</param>
    /// <returns>A successful outcome.</returns>
    public static AnchorRowResolution Ok(int row) => new(true, row, null);

    /// <summary>Creates a refusal.</summary>
    /// <param name="refusal">The refusal reason.</param>
    /// <returns>The refusal.</returns>
    public static AnchorRowResolution Refused(AnchorRowRefusalReason refusal) => new(false, null, refusal);
}
