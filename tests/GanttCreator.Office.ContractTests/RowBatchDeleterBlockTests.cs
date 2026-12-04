using GanttCreator.Core;

namespace GanttCreator.Office.ContractTests;

/// <summary>
/// The identity check behind Undo paste: the recorded ids must still appear exactly once,
/// in this table, as one contiguous block. Every failure mutates nothing.
/// </summary>
public sealed class RowBatchDeleterBlockTests
{
    private static readonly int[] _columnMap =
        [.. Enumerable.Range(1, GanttTableSchema.Default.Columns.Count)];

    private static readonly int _idIndex = IndexOf("Id");
    private static readonly int _parentIndex = IndexOf("ParentId");

    [Fact]
    public void A_contiguous_block_resolves_to_its_first_body_row()
    {
        GanttRowId first = GanttRowId.New();
        GanttRowId second = GanttRowId.New();
        IReadOnlyList<object?[]> body =
        [
            Row(GanttRowId.New()),
            Row(first),
            Row(second),
            Row(GanttRowId.New()),
        ];

        bool resolved = ExcelRowBatchDeleter.TryResolveBlock(
            body,
            [first, second],
            _columnMap,
            out int firstBodyIndex,
            out string? problem);

        Assert.True(resolved);
        Assert.Null(problem);
        Assert.Equal(2, firstBodyIndex);
    }

    [Theory]
    [InlineData(9, 1, 9)]
    [InlineData(9, 2, 10)]
    [InlineData(9, 7, 15)]
    [InlineData(20, 4, 23)]
    public void A_one_based_body_index_maps_to_its_worksheet_row(
        int firstBodyRow,
        int bodyIndex,
        int expected) =>
        Assert.Equal(expected, ExcelRowBatchDeleter.WorksheetRowFor(firstBodyRow, bodyIndex));

    [Fact]
    public void A_missing_row_is_refused()
    {
        GanttRowId present = GanttRowId.New();
        GanttRowId missing = GanttRowId.New();
        IReadOnlyList<object?[]> body = [Row(present)];

        bool resolved = ExcelRowBatchDeleter.TryResolveBlock(
            body,
            [present, missing],
            _columnMap,
            out _,
            out string? problem);

        Assert.False(resolved);
        Assert.Contains("missing", problem, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public void Non_contiguous_rows_are_refused()
    {
        GanttRowId first = GanttRowId.New();
        GanttRowId second = GanttRowId.New();
        IReadOnlyList<object?[]> body =
        [
            Row(first),
            Row(GanttRowId.New()),
            Row(second),
        ];

        bool resolved = ExcelRowBatchDeleter.TryResolveBlock(
            body,
            [first, second],
            _columnMap,
            out _,
            out string? problem);

        Assert.False(resolved);
        Assert.Contains("contiguous", problem, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public void A_duplicate_recorded_id_is_refused()
    {
        GanttRowId id = GanttRowId.New();
        IReadOnlyList<object?[]> body = [Row(id), Row(id)];

        bool resolved = ExcelRowBatchDeleter.TryResolveBlock(
            body,
            [id],
            _columnMap,
            out _,
            out string? problem);

        Assert.False(resolved);
        Assert.Contains("duplicated", problem, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public void No_ids_never_resolves()
    {
        bool resolved = ExcelRowBatchDeleter.TryResolveBlock(
            [Row(GanttRowId.New())],
            [],
            _columnMap,
            out int firstBodyIndex,
            out string? problem);

        Assert.False(resolved);
        Assert.Equal(-1, firstBodyIndex);
        Assert.NotNull(problem);
    }

    private static object?[] Row(GanttRowId id, GanttRowId? parent = null)
    {
        object?[] row = new object?[GanttTableSchema.Default.Columns.Count];
        row[_idIndex] = id.Value;
        if (parent is not null)
        {
            row[_parentIndex] = parent.Value;
        }

        return row;
    }

    private static int IndexOf(string columnName)
    {
        for (int index = 0; index < GanttTableSchema.Default.Columns.Count; index++)
        {
            if (GanttTableSchema.Default.Columns[index].Name == columnName)
            {
                return index;
            }
        }

        throw new InvalidOperationException($"'{columnName}' is not a Gantt schema column.");
    }
}
