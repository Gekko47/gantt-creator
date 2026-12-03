namespace GanttCreator.Office;

/// <summary>Typed reason a pasted batch was not fully written.</summary>
public enum GanttRowBatchRefusalReason
{
    /// <summary>The batch held no rows.</summary>
    NoRows = 0,

    /// <summary>No active Excel workbook exists.</summary>
    NoActiveWorkbook = 1,

    /// <summary>The visible <c>tblGanttData</c> table was not found.</summary>
    TableMissing = 2,

    /// <summary>The target worksheet or workbook is protected.</summary>
    TargetProtected = 3,

    /// <summary>The worksheet-row insert was refused, so nothing was written.</summary>
    RowInsertRefused = 4,

    /// <summary>Rows were inserted but the matrix write was refused.</summary>
    RowWriteRefused = 5,

    /// <summary>Type validation refused after the rows were written; the batch was rolled back.</summary>
    TypeOptionsUnavailable = 6,

    /// <summary>Fewer rows landed than requested.</summary>
    PartialWrite = 7,
}

/// <summary>
/// The typed result of one batch insert.
/// </summary>
/// <param name="Succeeded">Whether every requested row landed.</param>
/// <param name="InsertedRowCount">How many rows landed.</param>
/// <param name="FirstBodyRow">The first landed row's one-based body index.</param>
/// <param name="PaddingRowReserved">Whether the chart's 6pt bottom padding row survived.</param>
/// <param name="ReservedRowsNormalised">Whether the reserved rows were restored to their tokens.</param>
/// <param name="Refusal">The refusal reason when the batch did not fully succeed.</param>
/// <param name="TypeOptionsRefusal">The carried Type-options reason when that pass refused.</param>
/// <param name="WrittenIds">The engine ids of the rows that actually landed, in paste order.</param>
public sealed record GanttRowBatchOutcome(
    bool Succeeded,
    int InsertedRowCount,
    int? FirstBodyRow,
    bool PaddingRowReserved,
    bool ReservedRowsNormalised,
    GanttRowBatchRefusalReason? Refusal,
    TypeOptionsRefusalReason? TypeOptionsRefusal,
    IReadOnlyList<string> WrittenIds)
{
    /// <summary>Builds a successful outcome.</summary>
    /// <param name="insertedRowCount">How many rows landed.</param>
    /// <param name="firstBodyRow">The first landed row's one-based body index.</param>
    /// <param name="paddingRowReserved">Whether the padding row survived.</param>
    /// <param name="reservedRowsNormalised">Whether the reserved rows were normalised.</param>
    /// <param name="writtenIds">The ids that landed.</param>
    /// <returns>The outcome.</returns>
    public static GanttRowBatchOutcome Ok(
        int insertedRowCount,
        int firstBodyRow,
        bool paddingRowReserved,
        bool reservedRowsNormalised,
        IReadOnlyList<string> writtenIds) =>
        new(
            true,
            insertedRowCount,
            firstBodyRow,
            paddingRowReserved,
            reservedRowsNormalised,
            null,
            null,
            writtenIds);

    /// <summary>Builds a refusal outcome.</summary>
    /// <param name="reason">The refusal reason.</param>
    /// <param name="writtenIds">The ids that landed before the refusal, if any.</param>
    /// <param name="typeOptionsRefusal">The carried Type-options reason, when applicable.</param>
    /// <returns>The outcome.</returns>
    public static GanttRowBatchOutcome Refused(
        GanttRowBatchRefusalReason reason,
        IReadOnlyList<string>? writtenIds = null,
        TypeOptionsRefusalReason? typeOptionsRefusal = null) =>
        new(
            false,
            0,
            null,
            true,
            false,
            reason,
            typeOptionsRefusal,
            writtenIds ?? []);
}
