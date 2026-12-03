using GanttCreator.Core;

namespace GanttCreator.Office;

/// <summary>Typed reason a pasted batch could not be removed.</summary>
public enum RowBatchDeleteRefusalReason
{
    /// <summary>No active Excel workbook exists.</summary>
    NoActiveWorkbook = 0,

    /// <summary>The visible <c>tblGanttData</c> table was not found.</summary>
    TableMissing = 1,

    /// <summary>The target worksheet or workbook is protected.</summary>
    TargetProtected = 2,

    /// <summary>At least one recorded row is missing, moved or duplicated.</summary>
    RowsMoved = 3,

    /// <summary>The recorded block now has children, so deleting it would orphan them.</summary>
    HasChildren = 4,
}

/// <summary>
/// The typed result of one batch delete.
/// </summary>
/// <param name="Succeeded">Whether the recorded block was deleted.</param>
/// <param name="DeletedRowCount">How many rows were deleted.</param>
/// <param name="FirstDeletedRow">The deleted block's one-based body index before the delete.</param>
/// <param name="Refusal">The refusal reason when nothing was deleted.</param>
/// <param name="Detail">A diagnostic detail for a refusal, or <see langword="null"/>.</param>
public sealed record RowBatchDeleteOutcome(
    bool Succeeded,
    int DeletedRowCount,
    int? FirstDeletedRow,
    RowBatchDeleteRefusalReason? Refusal,
    string? Detail)
{
    /// <summary>Builds a successful outcome.</summary>
    /// <param name="deletedRowCount">How many rows were deleted.</param>
    /// <param name="firstDeletedRow">The deleted block's one-based body index.</param>
    /// <returns>The outcome.</returns>
    public static RowBatchDeleteOutcome Ok(int deletedRowCount, int firstDeletedRow) =>
        new(true, deletedRowCount, firstDeletedRow, null, null);

    /// <summary>Builds a refusal outcome.</summary>
    /// <param name="reason">The refusal reason.</param>
    /// <param name="detail">A diagnostic detail.</param>
    /// <returns>The outcome.</returns>
    public static RowBatchDeleteOutcome Refused(
        RowBatchDeleteRefusalReason reason,
        string? detail = null) =>
        new(false, 0, null, reason, detail);
}

/// <summary>
/// Narrow port for removing one identity-verified, contiguous block of pasted rows in one
/// operation. Protection is consulted first; every refusal mutates nothing.
/// </summary>
public interface IRowBatchDeleter
{
    /// <summary>
    /// Removes the recorded rows.
    /// </summary>
    /// <param name="ids">The engine ids the paste wrote, in paste order.</param>
    /// <param name="chart">The chart whose table is edited, or <see langword="null"/> for the first chart.</param>
    /// <returns>The typed outcome.</returns>
    RowBatchDeleteOutcome RemoveRows(IReadOnlyList<GanttRowId> ids, GanttChartRef? chart = null);
}
