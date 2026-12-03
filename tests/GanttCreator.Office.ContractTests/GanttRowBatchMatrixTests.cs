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
