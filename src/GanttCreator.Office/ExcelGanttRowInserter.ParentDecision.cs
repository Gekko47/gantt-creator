using System.Globalization;
using GanttCreator.Core;
using Excel = Microsoft.Office.Interop.Excel;

namespace GanttCreator.Office;

public partial class ExcelGanttRowInserter
{
    /// <summary>
    /// The parent decision for one insert (R5.16): the parent to write, the
    /// position to land at (null means append), and whether the insert must be
    /// refused before it mutates the sheet.
    /// </summary>
    private readonly record struct ParentDecision(
        GanttRowId? ParentId,
        int? Position,
        bool Refused);

    /// <summary>
    /// Resolves the new row's parent BEFORE the worksheet insert (R5.16).
    /// </summary>
    /// <remarks>
    /// <para>Four outcomes, in order:</para>
    /// <list type="number">
    /// <item><description>
    /// A Critical Interval attaches to the nearest eligible parent — searched
    /// upward from the selection first, then downward — and lands after that
    /// parent's last child. No eligible parent anywhere refuses the insert.
    /// </description></item>
    /// <item><description>
    /// Every other type keeps the R5.13 neighbour rule: inside a contiguous
    /// child run it joins that group; between a parent and its first child it
    /// becomes that parent's first child.
    /// </description></item>
    /// <item><description>
    /// The candidate parent is validated through
    /// <see cref="AddChildPlanner.Evaluate"/>. A rejection — or a type that may
    /// never be a child, such as a spacer or splitter — appends the row at the
    /// end of the table instead, so a child run is never split.
    /// </description></item>
    /// <item><description>
    /// Nothing to decide (an append, a header insert, or no outline writer)
    /// returns without reading the body at all.
    /// </description></item>
    /// </list>
    /// <para>
    /// This is the one place the insert reads before mutating. R5.16 records
    /// that exception, and the R5.13 "never reads" pin is amended to "never
    /// writes or regroups".
    /// </para>
    /// </remarks>
    /// <param name="type">The type the new row will have.</param>
    /// <param name="table">The Gantt data table, pre-insert.</param>
    /// <param name="position">The one-based body position the row would land at, or null for an append.</param>
    /// <param name="columnMap">The schema-column to table-column index map.</param>
    /// <returns>The decision.</returns>
    private ParentDecision DecideParent(
        GanttEntityType type,
        Excel.ListObject table,
        int? position,
        int[] columnMap)
    {
        bool critical = type == GanttEntityType.CriticalInterval;
        bool canJoinGroup = _outlineGroups is not null;

        // Nothing to decide: leave the append, header, and no-outline paths
        // exactly as they were, including their freedom from any body read.
        if (!critical && (!canJoinGroup || position is null || position.Value < 2))
        {
            return new ParentDecision(null, position, false);
        }

        List<object?[]> body = ReadBody(table);
        if (body.Count == 0)
        {
            return new ParentDecision(null, position, critical);
        }

        Dictionary<string, int> childCounts = CountChildren(body, columnMap);

        if (critical)
        {
            int anchor = position is null ? body.Count - 1 : position.Value - 2;
            if (anchor < 0 || anchor >= body.Count)
            {
                return new ParentDecision(null, position, true);
            }

            int? parentIndex = FindNearestEligibleParent(body, columnMap, anchor, childCounts, out GanttRowId? parentId);
            return parentIndex is null || parentId is null
                ? new ParentDecision(null, position, true)
                : new ParentDecision(
                    parentId,
                    PositionAfterChildren(body, columnMap, parentIndex.Value, parentId),
                    false);
        }

        int activeIndex = position!.Value - 2;
        if (activeIndex < 0 || activeIndex >= body.Count)
        {
            return new ParentDecision(null, position, false);
        }

        object?[] activeRow = body[activeIndex];
        object?[]? belowRow = position.Value < body.Count ? body[position.Value - 1] : null;

        GanttRowId? activeId = TryParseId(activeRow, columnMap);
        GanttRowId? activeParentId = TryParseParentId(activeRow, columnMap);
        GanttRowId? belowParentId = belowRow is null ? null : TryParseParentId(belowRow, columnMap);

        GanttRowId? candidate = null;
        if (activeParentId is not null && belowParentId == activeParentId)
        {
            candidate = activeParentId;
        }
        else if (activeParentId is null && activeId is not null && belowParentId == activeId)
        {
            candidate = activeId;
        }

        if (candidate is null)
        {
            return new ParentDecision(null, position, false);
        }

        int candidateIndex = -1;
        for (int index = 0; index < body.Count; index++)
        {
            if (TryParseId(body[index], columnMap) == candidate)
            {
                candidateIndex = index;
                break;
            }
        }

        if (candidateIndex < 0
            || !EntityTypeCatalog.TryParse(
                ExcelGanttRowProjection.CellText(body[candidateIndex], columnMap, "Type"),
                out GanttEntityType parentType))
        {
            return new ParentDecision(null, position, false);
        }

        object?[] parentRow = body[candidateIndex];
        string parentKey = candidate.Value;
        int existingChildren = childCounts.TryGetValue(parentKey, out int count) ? count : 0;
        AddChildRefusalReason? refusal = AddChildPlanner.Evaluate(
            parentType,
            candidate,
            TryParseParentId(parentRow, columnMap),
            existingChildren,
            type);

        // A rejected candidate, or a type that may never be a child, appends at
        // the end of the table: always a valid position, never splits a run.
        return refusal is null
            ? new ParentDecision(candidate, position, false)
            : new ParentDecision(null, null, false);
    }

    /// <summary>Counts each row's children by the parent id text it names.</summary>
    private static Dictionary<string, int> CountChildren(List<object?[]> body, int[] columnMap)
    {
        Dictionary<string, int> counts = new(StringComparer.Ordinal);
        foreach (object?[] row in body)
        {
            GanttRowId? parentId = TryParseParentId(row, columnMap);
            if (parentId is null)
            {
                continue;
            }

            string key = parentId.Value;
            counts[key] = counts.TryGetValue(key, out int count) ? count + 1 : 1;
        }

        return counts;
    }

    /// <summary>
    /// Finds the nearest row that can own a Critical Interval: upward from the
    /// anchor first, then downward (R5.16).
    /// </summary>
    private static int? FindNearestEligibleParent(
        List<object?[]> body,
        int[] columnMap,
        int anchor,
        Dictionary<string, int> childCounts,
        out GanttRowId? parentId)
    {
        parentId = null;
        for (int index = anchor; index >= 0; index--)
        {
            if (TryEligibleParent(body[index], columnMap, childCounts, out parentId))
            {
                return index;
            }
        }

        for (int index = anchor + 1; index < body.Count; index++)
        {
            if (TryEligibleParent(body[index], columnMap, childCounts, out parentId))
            {
                return index;
            }
        }

        return null;
    }

    /// <summary>Whether one row can own a Critical Interval.</summary>
    private static bool TryEligibleParent(
        object?[] row,
        int[] columnMap,
        Dictionary<string, int> childCounts,
        out GanttRowId? parentId)
    {
        parentId = null;
        GanttRowId? rowId = TryParseId(row, columnMap);
        if (rowId is null
            || !EntityTypeCatalog.TryParse(
                ExcelGanttRowProjection.CellText(row, columnMap, "Type"),
                out GanttEntityType rowType))
        {
            return false;
        }

        int childCount = childCounts.TryGetValue(rowId.Value, out int count) ? count : 0;
        if (AddChildPlanner.Evaluate(
                rowType,
                rowId,
                TryParseParentId(row, columnMap),
                childCount,
                GanttEntityType.CriticalInterval) is not null)
        {
            return false;
        }

        parentId = rowId;
        return true;
    }

    /// <summary>
    /// The position immediately after a parent's last existing child, or null
    /// when that is the end of the table (R5.16).
    /// </summary>
    private static int? PositionAfterChildren(
        List<object?[]> body,
        int[] columnMap,
        int parentIndex,
        GanttRowId parentId)
    {
        int lastIndex = parentIndex;
        for (int index = 0; index < body.Count; index++)
        {
            if (TryParseParentId(body[index], columnMap) == parentId)
            {
                lastIndex = index;
            }
        }

        return lastIndex == body.Count - 1 ? null : lastIndex + 2;
    }

    /// <summary>
    /// Reads the table's data body as a row matrix (R5.13), the same
    /// bulk read the projection authority and the regroup consume, so
    /// the inserter never re-derives a second copy of the body.
    /// </summary>
    /// <param name="table">The Gantt data table.</param>
    /// <returns>
    /// One array per body row, in body order; empty when the table
    /// has no body rows.
    /// </returns>
    private List<object?[]> ReadBody(Excel.ListObject table)
    {
        Excel.Range? dataBody = GetDataBodyRange(table);
        return dataBody is null
            ? []
            : ExcelValue2Matrix.ReadRows(GetRangeValue2(dataBody));
    }

    /// <summary>
    /// Parses a row's <c>Id</c> cell, or <see langword="null"/>
    /// when the cell is blank or unparseable.
    /// </summary>
    private static GanttRowId? TryParseId(object?[] row, int[] columnMap) =>
        GanttRowId.TryParse(
            ExcelGanttRowProjection.CellText(row, columnMap, "Id"),
            out GanttRowId? id) && id is not null
                ? id
                : null;

    /// <summary>
    /// Parses a row's <c>ParentId</c> cell, or <see langword="null"/>
    /// for a top-level row -- the same convention the shared projection
    /// applies, so a top-level run is matched by its blank cells.
    /// </summary>
    private static GanttRowId? TryParseParentId(object?[] row, int[] columnMap) =>
        GanttRowId.TryParse(
            ExcelGanttRowProjection.CellText(row, columnMap, "ParentId"),
            out GanttRowId? parentId) && parentId is not null
                ? parentId
                : null;

    /// <summary>
    /// Returns a copy of the scaffold with its <c>ParentId</c> set
    /// to the given parent, leaving every other column untouched.
    /// </summary>
    /// <param name="values">The scaffold row, in schema-column order.</param>
    /// <param name="parentId">The parent to assign.</param>
    /// <returns>The copied scaffold with the <c>ParentId</c> cell populated.</returns>
    private static object?[] WithParentId(
        IReadOnlyList<object?> values,
        GanttRowId parentId)
    {
        object?[] mutable = new object?[values.Count];
        for (int index = 0; index < values.Count; index++)
        {
            mutable[index] = values[index];
        }

        mutable[ExcelGanttRowProjection.SchemaIndexOf("ParentId")] = parentId.Value;
        return mutable;
    }

    /// <summary>
    /// Rebuilds the native outline from the post-insert table (R5.13),
    /// the same re-read/project/apply sequence the parent/child
    /// mutator's <c>Finish</c> uses, so the <c>-</c>/<c>+</c> controls
    /// reflect the new row's parent without waiting for the next
    /// Refresh. A regroup refusal degrades to the pre-D12 behaviour:
    /// the insert stands and the next Refresh rebuilds the outline.
    /// </summary>
    /// <param name="table">The Gantt data table, post-insert.</param>
    /// <param name="columnMap">The schema-column to table-column index map.</param>
    /// <param name="insertedBodyRow">
    /// The one-based body row the new row occupies, or <see langword="null"/> when the insert
    /// appended. Used only to report whether the new row is the one the plan refused.
    /// </param>
    /// <param name="chart">
    /// The chart that was inserted into, or <see langword="null"/> for the first chart (ADR-0078 D4),
    /// so the regroup lands on the same chart's table.
    /// </param>
    private void RegroupOutline(
        Excel.ListObject table,
        int[] columnMap,
        int? insertedBodyRow,
        GanttChartRef? chart)
    {
        if (_outlineGroups is null)
        {
            return;
        }

        List<object?[]> body = ReadBody(table);
        List<GanttEvent>? events = ExcelGanttRowProjection.ProjectRows(
            body,
            columnMap,
            out int? _,
            out int? _);
        if (events is null)
        {
            _trace?.Invoke("gantt.rowinsert regroup rows=" + body.Count + " projected=false");
            return;
        }

        // Forced: Excel copies the outline LEVEL of the row above into a row inserted inside a
        // group, so the new row already reports the child level while sitting outside the group's
        // span. The level-based skip would decline to group it and the row would be left ungrouped
        // in the sheet with no error - measured live 2026-11-09 (groups=0 while the plan had 2 and
        // the new row was inside one).
        OutlineGroupOutcome outcome = _outlineGroups.Apply(events, forceRegroup: true, chart: chart);

        // The plan is ALSO logged, because the writer's counts cannot distinguish the two ways a
        // regroup does nothing: an empty plan (nothing was grouped) and a plan whose groups the
        // writer judged already grouped (nothing was written). `RowsUngrouped` on the OUTCOME
        // counts rows the writer reset, not rows the planner refused, so it reads zero in both.
        OutlineGroupPlan plan = OutlineGroupPlanner.Plan(events);
        bool insertedGrouped = insertedBodyRow is { } row
            && plan.Groups.Any(group => group.ChildRowNumbers.Contains(row));
        bool insertedRefused = insertedBodyRow is { } refused
            && plan.RowsToUngroup.Contains(refused);

        _trace?.Invoke(
            "gantt.rowinsert regroup rows=" + body.Count
            + " events=" + events.Count
            + " groups=" + outcome.GroupsApplied
            + " ungrouped=" + outcome.RowsUngrouped
            + " refusal=" + (outcome.Refusal?.ToString() ?? "none")
            + " parents=" + events.Count(static @event => @event.ParentId is not null)
            + " plan-groups=" + plan.Groups.Count
            + " plan-ungroup=" + plan.RowsToUngroup.Count
            + " inserted=" + (insertedBodyRow?.ToString(CultureInfo.InvariantCulture) ?? "none")
            + " inserted-grouped=" + insertedGrouped
            + " inserted-refused=" + insertedRefused);
    }

    private static void WriteRow(
        Excel.Range rowRange,
        IReadOnlyList<object?> values,
        int[] columnMap)
    {
#pragma warning disable CA1814 // Excel Range.Value2 requires a rectangular SAFEARRAY.
        object[,] matrix = new object[1, columnMap.Length];
        for (int schemaIndex = 0; schemaIndex < values.Count; schemaIndex++)
        {
            int tableIndex = columnMap[schemaIndex];
            if (tableIndex > 0)
            {
                matrix[0, tableIndex - 1] = values[schemaIndex] ?? string.Empty;
            }
        }

        rowRange.Value2 = matrix;
#pragma warning restore CA1814
    }

    /// <summary>
    /// Resolves where the new row goes, from the active cell (ADR-0035 D3).
    /// </summary>
    /// <param name="application">The application, for the active cell.</param>
    /// <param name="table">The Gantt table.</param>
    /// <param name="rows">The table's list rows.</param>
    /// <returns>
    /// The one-based list position to insert at, or <see langword="null"/> to APPEND
    /// at the end of the body.
    /// </returns>
    /// <remarks>
    /// <para>
    /// This restores the R2.8 rule, which ADR-0035's append-only form had removed.
    /// The owner's ruling is conditional and both branches are load-bearing:
    /// an active cell INSIDE the table inserts immediately below it, and an active
    /// cell anywhere else -- another sheet, the header, the padding row -- appends.
    /// </para>
    /// <para>
    /// The active row is converted to a body index by subtracting the TABLE's first
    /// row, which is the header. That makes the arithmetic one-based already, so
    /// <c>bodyIndex + 1</c> is "the row after the selected one". A body index of 0
    /// means the header was selected and the new row goes to the top.
    /// </para>
    /// </remarks>
    private int? GetInsertionPosition(
        Excel.Application application,
        Excel.ListObject table,
        Excel.ListRows rows)
    {
        Excel.Range? activeCell = GetActiveCell(application);
        if (!GetTableActive(table) || activeCell is null)
        {
            return null;
        }

        Excel.Range tableRange = GetTableRange(table);
        int tableFirstRow = GetRangeRow(tableRange);
        int activeRow = GetRangeRow(activeCell);
        int bodyIndex = activeRow - tableFirstRow;
        int rowCount = GetListRowCount(rows);

        // Outside the body in either direction: not a position the user can name.
        if (bodyIndex < 0 || bodyIndex > rowCount)
        {
            return null;
        }

        if (bodyIndex == 0)
        {
            return 1;
        }

        // The LAST body row appends rather than inserting below itself, which would
        // be the same place by a different route.
        return bodyIndex == rowCount ? null : bodyIndex + 1;
    }

    // Excel's own values, carried as named constants rather than PIA enums: the
    // interop assembly Office compiles against does not expose XlInsertionShift or
    // XlInsertFormatOrigin, and these are the exact values a live probe drove
    // Rows.Insert with successfully.
    private const int _excelShiftDown = -4121; // xlShiftDown

    // 1 = XlInsertFormatOrigin.xlFormatFromRightOrBelow, NOT the default 0
    // (xlFormatFromLeftOrAbove). The default copies the format of the row ABOVE into
    // the inserted row, and the row above an appended activity is the last body row,
    // which carries the pastel-red Start/Finish fills of the validation report. Excel
    // copies cell interiors with the format, so every add cloned that pink into the
    // row it created -- exactly one row lower than the previous clone, which is the
    // reported "a warning fill appears one row below the entity, and the next add puts
    // another one below that" trail. This constant previously read -4142, which is not
    // a member of XlInsertFormatOrigin at all; Excel ignored it, fell back to the
    // default, and cloned the fill. Measured 2026-11-09 against Excel 16.0.
    private const int _excelFormatFromRightOrBelow = 1;

}
