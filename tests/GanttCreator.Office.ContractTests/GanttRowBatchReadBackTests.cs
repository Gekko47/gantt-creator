using GanttCreator.Core;

namespace GanttCreator.Office.ContractTests;

/// <summary>
/// The plan §6.4 read-back comparison: the re-read block must match the matrix that was
/// written, and every mismatch must be named rather than reported as success.
/// </summary>
public sealed class GanttRowBatchReadBackTests
{
    private static readonly int[] _columnMap =
        [.. Enumerable.Range(1, GanttTableSchema.Default.Columns.Count)];

    [Fact]
    public void A_matching_block_has_no_mismatch()
    {
        GanttRowDto activity = Activity(
            "G-0123456789abcdef0123456789abcdef",
            "Design",
            new DateOnly(2024, 1, 1),
            new DateOnly(2024, 1, 5),
            "A-1");
        GanttRowDto spacer = Spacer("G-0123456789abcdef0123456789abcdee");

        string? mismatch = ExcelGanttRowInserter.CompareBatch(
            [Row(activity), Row(spacer)],
            0,
            [activity, spacer],
            _columnMap);

        Assert.Null(mismatch);
    }

    [Fact]
    public void A_numeric_activity_id_round_trips_through_the_comparison()
    {
        // Excel stores a numeric-looking Activity ID as a number, so the read-back cell is a
        // double. `CellText`'s `as string` turned that into an empty string and the comparison
        // refused a complete paste (live 2026-12-04 23:42:36: expected '111', read '').
        GanttRowDto row = Activity(
            "G-0123456789abcdef0123456789abcdef",
            "Design",
            new DateOnly(2024, 1, 1),
            new DateOnly(2024, 1, 5),
            "111");
        object?[] written = Row(row);
        written[SchemaIndex("Activity ID")] = 111d;

        Assert.Null(ExcelGanttRowInserter.CompareBatch([written], 0, [row], _columnMap));
    }

    [Fact]
    public void A_numeric_cell_reads_as_invariant_text()
    {
        object?[] written = new object?[GanttTableSchema.Default.Columns.Count];
        written[SchemaIndex("Activity ID")] = 111d;

        Assert.Equal("111", ExcelGanttRowProjection.CellText(written, _columnMap, "Activity ID"));
    }

    [Fact]
    public void A_written_block_is_compared_from_its_own_first_row()
    {
        // ReadWrittenBlock returns the written rows only, so the block's first row is index 0. Live
        // 2026-12-04 22:29-22:30 passed firstBodyRow - 1 here, so every paste that did not start at
        // body row 1 reported "Fewer rows were written than requested." despite a complete write.
        GanttRowDto activity = Activity(
            "G-0123456789abcdef0123456789abcdef",
            "Design",
            new DateOnly(2024, 1, 1),
            new DateOnly(2024, 1, 5),
            "A-1");
        GanttRowDto spacer = Spacer("G-0123456789abcdef0123456789abcdee");

        Assert.Null(ExcelGanttRowInserter.CompareBatch(
            [Row(activity), Row(spacer)],
            0,
            [activity, spacer],
            _columnMap));

        Assert.Equal(
            "Fewer rows were written than requested.",
            ExcelGanttRowInserter.CompareBatch(
                [Row(activity), Row(spacer)],
                3,
                [activity, spacer],
                _columnMap));
    }

    [Fact]
    public void A_serial_date_round_trips()
    {
        GanttRowDto row = Activity(
            "G-0123456789abcdef0123456789abcdef",
            "Design",
            new DateOnly(2024, 1, 1),
            null,
            null);

        string? mismatch = ExcelGanttRowInserter.CompareBatch(
            [Row(row, startSerial: true)],
            0,
            [row],
            _columnMap);

        Assert.Null(mismatch);
    }

    [Fact]
    public void A_shifted_block_still_reports_every_row_that_landed()
    {
        GanttRowDto first = Activity(
            "G-0123456789abcdef0123456789abcdef", "Design", null, null, "A-1");
        GanttRowDto second = Activity(
            "G-0123456789abcdef0123456789abcdee", "Build", null, null, "A-2");

        List<string> landed = ExcelGanttRowInserter.LandedIds(
            [Row(Spacer("G-0123456789abcdef0123456789abcdef0")), Row(first), Row(second)],
            [first, second],
            _columnMap);

        Assert.Equal<string>(
            ["G-0123456789abcdef0123456789abcdef", "G-0123456789abcdef0123456789abcdee"],
            landed);
    }

    [Fact]
    public void A_row_that_did_not_land_is_not_reported_for_undo()
    {
        GanttRowDto first = Activity(
            "G-0123456789abcdef0123456789abcdef", "Design", null, null, "A-1");
        GanttRowDto missing = Activity(
            "G-0123456789abcdef0123456789abcdee", "Build", null, null, "A-2");

        List<string> landed = ExcelGanttRowInserter.LandedIds(
            [Row(first)],
            [first, missing],
            _columnMap);

        Assert.Equal<string>(["G-0123456789abcdef0123456789abcdef"], landed);
    }

    [Fact]
    public void A_wrong_type_is_a_mismatch()
    {
        GanttRowDto row = Activity(
            "G-0123456789abcdef0123456789abcdef",
            "Design",
            new DateOnly(2024, 1, 1),
            new DateOnly(2024, 1, 5),
            null);
        object?[] written = Row(row);
        written[SchemaIndex("Type")] = "Spacer";

        string? mismatch = ExcelGanttRowInserter.CompareBatch([written], 0, [row], _columnMap);

        Assert.Contains("Type", mismatch, StringComparison.Ordinal);
    }

    [Fact]
    public void A_wrong_date_is_a_mismatch()
    {
        GanttRowDto row = Activity(
            "G-0123456789abcdef0123456789abcdef",
            "Design",
            new DateOnly(2024, 1, 1),
            new DateOnly(2024, 1, 5),
            null);
        object?[] written = Row(row);
        written[SchemaIndex("Start")] = new DateTime(2024, 1, 2);

        string? mismatch = ExcelGanttRowInserter.CompareBatch([written], 0, [row], _columnMap);

        Assert.Contains("date", mismatch, StringComparison.Ordinal);
    }

    [Fact]
    public void A_repeated_id_is_a_mismatch()
    {
        GanttRowDto row = Activity(
            "G-0123456789abcdef0123456789abcdef",
            "Design",
            new DateOnly(2024, 1, 1),
            new DateOnly(2024, 1, 5),
            null);

        string? mismatch = ExcelGanttRowInserter.CompareBatch(
            [Row(row), Row(row)],
            0,
            [row, row],
            _columnMap);

        Assert.Contains("repeated", mismatch, StringComparison.Ordinal);
    }

    [Fact]
    public void A_short_block_is_a_mismatch()
    {
        GanttRowDto row = Activity(
            "G-0123456789abcdef0123456789abcdef",
            "Design",
            new DateOnly(2024, 1, 1),
            new DateOnly(2024, 1, 5),
            null);

        string? mismatch = ExcelGanttRowInserter.CompareBatch([], 0, [row], _columnMap);

        Assert.Contains("Fewer rows", mismatch, StringComparison.Ordinal);
    }

    [Fact]
    public void A_spacer_that_holds_text_is_a_mismatch()
    {
        GanttRowDto spacer = Spacer("G-0123456789abcdef0123456789abcdee");
        object?[] written = Row(spacer);
        written[SchemaIndex("Description")] = "leftover";

        string? mismatch = ExcelGanttRowInserter.CompareBatch([written], 0, [spacer], _columnMap);

        Assert.Contains("Description", mismatch, StringComparison.Ordinal);
    }

    private static GanttRowDto Activity(
        string id,
        string description,
        DateOnly? start,
        DateOnly? finish,
        string? activityId) =>
        new(
            1,
            id,
            laneId: null,
            stackIndex: null,
            typeText: "As-Planned Activity",
            description: description,
            start: start,
            finish: finish,
            parentId: null,
            styleKey: "AsPlannedActivity",
            labelPositionText: null,
            fillColourText: null,
            strokeColourText: null,
            visible: null,
            sortOrder: null,
            dateLabelPositionText: null,
            activityId: activityId);

    private static GanttRowDto Spacer(string id) =>
        new(
            2,
            id,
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

    private static object?[] Row(GanttRowDto row, bool startSerial = false)
    {
        object?[] cells = new object?[GanttTableSchema.Default.Columns.Count];
        cells[SchemaIndex("Id")] = row.Id;
        cells[SchemaIndex("Type")] = row.TypeText;
        cells[SchemaIndex("Description")] = row.Description;
        cells[SchemaIndex("Activity ID")] = row.ActivityId;
        cells[SchemaIndex("Start")] = startSerial && row.Start is { } start
            ? start.ToDateTime(TimeOnly.MinValue).ToOADate()
            : row.Start is { } plainStart ? plainStart.ToDateTime(TimeOnly.MinValue) : null;
        cells[SchemaIndex("Finish")] = row.Finish is { } finish
            ? finish.ToDateTime(TimeOnly.MinValue)
            : null;
        return cells;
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
