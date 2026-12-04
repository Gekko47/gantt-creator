using GanttCreator.Core;

namespace GanttCreator.Office.ContractTests;

public sealed class GanttRowBatchMatrixTests
{
    [Fact]
    public void Matrix_is_written_by_named_column_and_live_width()
    {
        GanttRowDto row = new(
            1,
            "G-0123456789abcdef0123456789abcdef",
            laneId: null,
            stackIndex: null,
            typeText: "As-Planned Activity",
            description: "Design",
            start: new DateOnly(2024, 1, 1),
            finish: new DateOnly(2024, 1, 5),
            parentId: null,
            styleKey: "AsPlannedActivity",
            labelPositionText: null,
            fillColourText: null,
            strokeColourText: null,
            visible: null,
            sortOrder: null,
            dateLabelPositionText: null,
            activityId: "A-1");

        int[] map = NewMap();
        map[SchemaIndex("Type")] = 1;
        map[SchemaIndex("Activity ID")] = 2;
        map[SchemaIndex("Description")] = 3;
        map[SchemaIndex("Start")] = 4;
        map[SchemaIndex("Finish")] = 5;

        object[,] matrix = ExcelGanttRowInserter.BuildMatrix([row], map, liveWidth: 5);

        Assert.Equal(1, matrix.GetLength(0));
        Assert.Equal(5, matrix.GetLength(1));
        Assert.Equal("As-Planned Activity", matrix[0, 0]);
        Assert.Equal("A-1", matrix[0, 1]);
        Assert.Equal("Design", matrix[0, 2]);
        Assert.Equal(new DateTime(2024, 1, 1), matrix[0, 3]);
        Assert.Equal(new DateTime(2024, 1, 5), matrix[0, 4]);
    }

    [Theory]
    [InlineData(0, true)]
    [InlineData(1, true)]
    [InlineData(2, false)]
    public void Only_an_empty_or_single_row_table_offers_its_blank_row_for_reuse(
        int existingBodyRows,
        bool expected) =>
        Assert.Equal(expected, ExcelGanttRowInserter.MayReuseInitialBlankRow(existingBodyRows));

    [Fact]
    public void Matrix_skips_a_schema_column_absent_from_the_live_table()
    {
        GanttRowDto row = new(
            1,
            "G-0123456789abcdef0123456789abcdef",
            laneId: null,
            stackIndex: null,
            typeText: "Spacer",
            description: null,
            start: null,
            finish: null,
            parentId: null,
            styleKey: "Spacer",
            labelPositionText: null,
            fillColourText: null,
            strokeColourText: null,
            visible: null,
            sortOrder: null,
            dateLabelPositionText: null,
            activityId: null);

        int[] map = NewMap();
        map[SchemaIndex("Type")] = 1;
        map[SchemaIndex("Description")] = 2;
        map[SchemaIndex("Start")] = 5;

        object[,] matrix = ExcelGanttRowInserter.BuildMatrix([row], map, liveWidth: 2);

        Assert.Equal(2, matrix.GetLength(1));
        Assert.Equal("Spacer", matrix[0, 0]);
        Assert.Equal(string.Empty, matrix[0, 1]);
    }

#pragma warning disable CA1814 // The repair consumes the Excel Range.Value2 matrix shape.
    [Fact]
    public void A_cell_the_block_write_did_not_take_is_written_back()
    {
        // Live 2026-12-04: the block Value2 write returned without throwing while one mapped cell
        // stayed blank, so Id, Type and Description round-tripped and Activity ID did not. The
        // repair confirms each mapped cell and writes back only the ones the block did not take.
        object[,] matrix = { { "As-Planned Activity", "A-1", "Design" } };
        int[] map = NewMap();
        map[SchemaIndex("Type")] = 1;
        map[SchemaIndex("Activity ID")] = 2;
        map[SchemaIndex("Description")] = 3;

        Dictionary<(int Row, int Column), object?> cells = new()
        {
            [(1, 1)] = "As-Planned Activity",
            [(1, 2)] = null,
            [(1, 3)] = "Design",
        };
        List<(int Row, int Column, object? Value)> writes = [];

        int repaired = ExcelGanttRowInserter.RepairUnwrittenCells(
            matrix,
            map,
            liveWidth: 3,
            (row, column) => cells[(row, column)],
            (row, column, value) =>
            {
                cells[(row, column)] = value;
                writes.Add((row, column, value));
            });

        Assert.Equal(1, repaired);
        Assert.Equal((1, 2, (object?)"A-1"), writes[0]);
        Assert.Equal("A-1", cells[(1, 2)]);
    }

    [Fact]
    public void A_cell_that_already_holds_a_value_is_not_rewritten()
    {
        object[,] matrix = { { "As-Planned Activity", "A-1" } };
        int[] map = NewMap();
        map[SchemaIndex("Type")] = 1;
        map[SchemaIndex("Activity ID")] = 2;

        int writes = 0;
        int repaired = ExcelGanttRowInserter.RepairUnwrittenCells(
            matrix,
            map,
            liveWidth: 2,
            (_, _) => "landed",
            (_, _, _) => writes++);

        Assert.Equal(0, repaired);
        Assert.Equal(0, writes);
    }

    [Fact]
    public void An_unmapped_or_out_of_width_column_is_never_read_or_written()
    {
        object[,] matrix = { { "As-Planned Activity", string.Empty } };
        int[] map = NewMap();
        map[SchemaIndex("Type")] = 1;
        map[SchemaIndex("Activity ID")] = -1;
        map[SchemaIndex("Description")] = 9;

        int reads = 0;
        int writes = 0;
        int repaired = ExcelGanttRowInserter.RepairUnwrittenCells(
            matrix,
            map,
            liveWidth: 2,
            (_, column) =>
            {
                reads++;
                Assert.Equal(1, column);
                return "landed";
            },
            (_, _, _) => writes++);

        Assert.Equal(0, repaired);
        Assert.Equal(0, writes);
        Assert.Equal(1, reads);

        // An expected blank is skipped as well: mapping Activity ID to a live column whose matrix
        // value is the empty string must not trigger a write, even though that cell reads blank.
        map[SchemaIndex("Activity ID")] = 2;
        writes = 0;
        repaired = ExcelGanttRowInserter.RepairUnwrittenCells(
            matrix,
            map,
            liveWidth: 2,
            (_, column) => column == 1 ? "landed" : null,
            (_, _, _) => writes++);

        Assert.Equal(0, repaired);
        Assert.Equal(0, writes);
    }

#pragma warning restore CA1814
    [Fact]
    public void The_verification_block_reads_the_written_cells_row_by_row()
    {
        // The verification compares the matrix with the WRITTEN RANGE, cell by cell, because the
        // bulk DataBodyRange read returned blank for a cell the written range reported present
        // (live 2026-12-04 20:33:14). This pins the cell-to-block mapping that read depends on.
        List<object?[]> block = ExcelGanttRowInserter.BuildBlock(
            2,
            3,
            (row, column) => $"{row}:{column}");

        Assert.Equal(2, block.Count);
        Assert.Equal<object?>(["1:1", "1:2", "1:3"], block[0]);
        Assert.Equal<object?>(["2:1", "2:2", "2:3"], block[1]);
    }

    private static int[] NewMap()
    {
        int[] map = new int[GanttTableSchema.Default.Columns.Count];
        Array.Fill(map, -1);
        return map;
    }

    private static int SchemaIndex(string name)
    {
        IReadOnlyList<GanttTableColumn> columns = GanttTableSchema.Default.Columns;
        for (int index = 0; index < columns.Count; index++)
        {
            if (string.Equals(columns[index].Name, name, StringComparison.Ordinal))
            {
                return index;
            }
        }

        throw new InvalidOperationException($"Schema column '{name}' is missing.");
    }
}
