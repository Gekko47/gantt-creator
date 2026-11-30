using System.Globalization;
using GanttCreator.Core;
using Excel = Microsoft.Office.Interop.Excel;

namespace GanttCreator.Office;

/// <summary>
/// Live adapter that rebuilds the native Excel outline of the Gantt table from the
/// validated hierarchy (R4.7D, ADR-0026 D5).
/// </summary>
/// <param name="application">
/// The Excel application object, or <see langword="null"/> when the host supplied
/// none. A foreign object fails the interface cast and degrades to the
/// no-active-workbook refusal with no mutation.
/// </param>
/// <param name="protectionGuard">
/// The protection guard, consulted first per ADR-0008 D4 because this adapter
/// mutates.
/// </param>
/// <param name="trace">
/// Optional diagnostic sink for every outline span written, or <see langword="null"/>
/// for no trace. The production sink degrades internally and must not throw.
/// </param>
/// <remarks>
/// <para>
/// <b>Body rows map to worksheet rows.</b> The plan works in
/// <see cref="GanttEvent.RowNumber"/> -- the body-row index -- because only the
/// Office layer knows where the table sits. This adapter resolves the body's first
/// worksheet row once and offsets, so the plan never has to know about Excel
/// coordinates.
/// </para>
/// <para>
/// <b>Collapse state is preserved.</b> The reset pass only clears rows that are
/// currently grouped and no longer planned, and the group pass only writes a span
/// that is not already at the child level. Rows already at
/// <c>TopLevelOutlineLevel</c>, and spans that already carry
/// <c>ChildOutlineLevel</c>, are left alone: writing their level re-evaluates the
/// outline, may re-expand every collapsed group, and moves every
/// <c>xlMoveAndSize</c> shape over the span. A collapsed parent therefore stays
/// collapsed across a <c>Refresh</c> instead of being re-expanded under the user.
/// </para>
/// <para>
/// The <c>internal virtual</c> seams isolate the COM parameterised properties for
/// contract tests; the real grouping round-trip is exercised by the tagged
/// live-Office integration test.
/// </para>
/// </remarks>
public class ExcelOutlineGroupWriter(
    object? application,
    IWorksheetProtectionGuard? protectionGuard = null,
    Action<string>? trace = null) : ExcelTableAdapterBase, IOutlineGroupPort
{
    private readonly Excel.Application? _application = application as Excel.Application;
    private readonly IWorksheetProtectionGuard _protectionGuard = protectionGuard ?? new ExcelWorksheetProtectionGuard(application);

    /// <summary>
    /// Optional diagnostic sink for every outline span this adapter writes, or
    /// <see langword="null"/> for no trace.
    /// </summary>
    /// <remarks>
    /// Writing a body row's outline level re-evaluates the group, and Excel may
    /// un-hide its rows while doing so; a collapse/expand hides or shows those rows
    /// outright. Either way every <c>xlMoveAndSize</c> chart shape over the span is
    /// moved or resized by the host. The lines name the spans this adapter touched,
    /// so a live log can tie a stale shape to the exact outline write. The production
    /// sink is the rolling log and must not throw.
    /// </remarks>
    private readonly Action<string>? _trace = trace;

    /// <summary>The outline level of a row that is not inside any group.</summary>
    internal const int TopLevelOutlineLevel = 1;

    /// <summary>The outline level of a child row, one group beneath its parent.</summary>
    internal const int ChildOutlineLevel = 2;

    /// <summary>
    /// The one visible column that carries the hierarchy indent (R5.18i). The name is the
    /// schema's display name, never a column position: the schema's left-hand columns move
    /// with the workbook layout, and an index would indent whatever happened to sit there.
    /// </summary>
    internal const string IndentColumnName = "Description";

    /// <inheritdoc />
    public OutlineCollapseOutcome SetCollapsed(
        OutlineCollapseDirection direction,
        GanttChartRef? chart = null)
    {
        Excel.Application? application = _application;
        Excel.Workbook? workbook = application?.ActiveWorkbook;
        if (workbook is null)
        {
            return OutlineCollapseOutcome.Refused(OutlineCollapseRefusalReason.NoActiveWorkbook);
        }

        if (!TryFindTableFor(workbook.Sheets, chart, out Excel.Worksheet? worksheet, out Excel.ListObject? table)
            || worksheet is null
            || table is null)
        {
            return OutlineCollapseOutcome.Refused(OutlineCollapseRefusalReason.TableMissing);
        }

        // First check in a mutating adapter (ADR-0008 D4), before any COM write.
        ProtectionGuardOutcome protection = _protectionGuard.QueryTarget(worksheet);
        if (protection != ProtectionGuardOutcome.NotProtected)
        {
            return OutlineCollapseOutcome.Refused(
                protection == ProtectionGuardOutcome.NoActiveWorkbook
                    ? OutlineCollapseRefusalReason.NoActiveWorkbook
                    : OutlineCollapseRefusalReason.TargetProtected);
        }

        Excel.Range? body = GetTableBody(table);
        if (body is null)
        {
            return OutlineCollapseOutcome.Ok(0);
        }

        if (ReadFirstWorksheetRow(body) is not { } firstWorksheetRow)
        {
            return OutlineCollapseOutcome.Ok(0);
        }

        // Read the outline the sheet currently carries. This is a PRESENTATION
        // command, so the groups it acts on are the groups the user can see
        // through Excel's own +/- controls -- not a second derivation of the
        // hierarchy, which stays the model (ADR-0026 D5). A collapsed child
        // still reports its level, so the read works for a collapsed group
        // too.
        int bodyRowCount = GetBodyRowCount(body);
        List<OutlineRowLevel> levels = new List<OutlineRowLevel>(bodyRowCount);
        for (int rowNumber = 1; rowNumber <= bodyRowCount; rowNumber++)
        {
            Excel.Range? range = GetRowsRange(
                worksheet,
                firstWorksheetRow + rowNumber - 1,
                firstWorksheetRow + rowNumber - 1);
            if (range is null)
            {
                continue;
            }

            levels.Add(new OutlineRowLevel(
                rowNumber,
                ReadOutlineLevel(range) ?? TopLevelOutlineLevel));
        }

        OutlineCollapsePlan plan = OutlineCollapsePlanner.Plan(levels, direction);

        // Nothing to write is a successful no-op, not a refusal: a sheet with
        // no group has no relationship to collapse, and the user asked for a
        // state that already holds.
        if (plan.IsEmpty)
        {
            return OutlineCollapseOutcome.Ok(0);
        }

        // The plan names BODY rows; the sheet's rows are offset by the
        // table's header row, which only this layer knows.
        bool hidden = direction == OutlineCollapseDirection.Collapse;
        int written = 0;
        foreach (int bodyRow in plan.ChildRowNumbers)
        {
            Excel.Range? range = GetRowsRange(
                worksheet,
                firstWorksheetRow + bodyRow - 1,
                firstWorksheetRow + bodyRow - 1);
            if (range is null)
            {
                continue;
            }

            if (SetRowHidden(range, hidden))
            {
                written++;
                _trace?.Invoke(string.Create(
                    CultureInfo.InvariantCulture,
                    $"gantt.outline collapse body-row={bodyRow} hidden={hidden}"));
            }
        }

        return OutlineCollapseOutcome.Ok(written);
    }

    /// <summary>
    /// Writes a row's hidden flag. Test seam over the COM <c>EntireRow.Hidden</c>
    /// setter.
    /// </summary>
    /// <param name="range">The row to write.</param>
    /// <param name="hidden">Whether the row is hidden.</param>
    /// <returns>Whether the host accepted the write.</returns>
    /// <remarks>
    /// <para>
    /// The write goes through <c>EntireRow.Hidden</c>, not
    /// <c>Range.Hidden</c>. A live probe measured the difference: on an
    /// unprotected sheet, <c>Range("A3:C3").Hidden = $true</c> is REFUSED with
    /// COMException <c>0x800A03EC</c> ("Unable to set the Hidden property of the
    /// Range class"), while the identically-shaped
    /// <c>Range("A3:C3").EntireRow.Hidden = $true</c> is ACCEPTED. The refusal
    /// is specific to the accessor, not to the span.
    /// </para>
    /// <para>
    /// <b>Why this is the native control's own state.</b> A live probe measured
    /// that Excel's own collapse leaves the group's child rows
    /// <c>Hidden = $true</c> and its parent <c>Hidden = $false</c>, and that
    /// Excel's own expand clears the child rows' flag and leaves the parent's
    /// alone. Writing exactly those rows therefore reproduces the native
    /// control's result rather than a look-alike of it.
    /// </para>
    /// </remarks>
    internal virtual bool SetRowHidden(Excel.Range range, bool hidden)
    {
        ArgumentNullException.ThrowIfNull(range);

        range.EntireRow.Hidden = hidden;
        return true;
    }

    /// <inheritdoc />
    public OutlineGroupOutcome Apply(
        IReadOnlyList<GanttEvent> events,
        bool forceRegroup = false,
        GanttChartRef? chart = null)
    {
        ArgumentNullException.ThrowIfNull(events);

        Excel.Application? application = _application;
        Excel.Workbook? workbook = application?.ActiveWorkbook;
        if (workbook is null)
        {
            return OutlineGroupOutcome.Refused(OutlineGroupRefusalReason.NoActiveWorkbook);
        }

        if (!TryFindTableFor(workbook.Sheets, chart, out Excel.Worksheet? worksheet, out Excel.ListObject? table)
            || worksheet is null
            || table is null)
        {
            return OutlineGroupOutcome.Refused(OutlineGroupRefusalReason.TableMissing);
        }

        // First check in a mutating adapter (ADR-0008 D4), before any COM write.
        ProtectionGuardOutcome protection = _protectionGuard.QueryTarget(worksheet);
        if (protection != ProtectionGuardOutcome.NotProtected)
        {
            return OutlineGroupOutcome.Refused(
                protection == ProtectionGuardOutcome.NoActiveWorkbook
                    ? OutlineGroupRefusalReason.NoActiveWorkbook
                    : OutlineGroupRefusalReason.TargetProtected);
        }

        Excel.Range? body = GetTableBody(table);
        if (body is null)
        {
            return OutlineGroupOutcome.Ok(0, 0);
        }

        if (ReadFirstWorksheetRow(body) is not { } firstWorksheetRow)
        {
            return OutlineGroupOutcome.Ok(0, 0);
        }

        OutlineGroupPlan plan = OutlineGroupPlanner.Plan(events);

        // Read the outline level of every body row before anything is written,
        // so the reset pass below only clears rows that are currently grouped
        // and no longer planned. Writing level 1 to a level-1 parent row (or any
        // row of an active group) re-evaluates the outline and re-expands every
        // collapsed group, which is exactly what a Refresh must not do to a
        // user's collapsed presentation state.
        int bodyRowCount = GetBodyRowCount(body);
        Dictionary<int, int> currentLevels = new Dictionary<int, int>(bodyRowCount);
        for (int rowNumber = 1; rowNumber <= bodyRowCount; rowNumber++)
        {
            Excel.Range? range = GetRowsRange(worksheet, firstWorksheetRow + rowNumber - 1, firstWorksheetRow + rowNumber - 1);
            currentLevels[rowNumber] = range is not null
                ? ReadOutlineLevel(range) ?? TopLevelOutlineLevel
                : TopLevelOutlineLevel;
        }

        // The reset pass covers the table's own rows, not just the events supplied:

        // Stale groups are cleared first: Excel refuses to regroup a sheet whose
        // outline disagrees with the request. The two lists never overlap, so the
        // order of these phases cannot change the outcome.
        //
        // EVERY body row the plan does not group is reset, not merely the rows the
        // planner flagged. `RowsToUngroup` covers only the rows the CURRENT hierarchy
        // cannot express -- a child above its parent, a run broken by an unrelated
        // row. It knows nothing about a child that WAS grouped by a previous Refresh
        // and is no longer a child: when a parent is deleted its children are
        // promoted, the new plan contains no group for them, and they are absent from
        // `RowsToUngroup` too. Their stale level-2 outline therefore survived the
        // Refresh, so the sheet kept a collapse control for a hierarchy that no
        // longer existed, and re-collapsing it hid a top-level row.
        int ungrouped = 0;
        foreach ((int first, int last) in ContiguousRanges(RowsToReset(plan, bodyRowCount, currentLevels)))
        {
            if (UngroupRange(worksheet, firstWorksheetRow, first, last))
            {
                ungrouped++;
                _trace?.Invoke(string.Create(
                    CultureInfo.InvariantCulture,
                    $"gantt.outline ungroup body-rows={first}-{last}"));
            }
        }

        int applied = 0;
        foreach (OutlineGroup group in plan.Groups)
        {
            if (group.ChildRowNumbers.Count == 0)
            {
                continue;
            }

            // A span whose every row already carries the child level is not
            // rewritten. Writing the level again is the same re-evaluation the reset
            // pass above deliberately avoids on top-level rows: the host may treat
            // it as a grouping change, and the grouped rows are exactly the ones a
            // collapsed group hides. Measured 2026-11-03: a no-op Refresh re-groups the
            // same two rows every time, and that write is a shape-moving side effect
            // the delta cache cannot see. Rebuilding the hierarchy is still the rule --
            // a span that is new, resized, or moved is written because at least one of
            // its rows is not at the child level yet.
            //
            // <b>`forceRegroup` exists because the level is not proof of membership.</b>
            // Measured live 2026-11-09 through the Add activity path: Excel copies the
            // outline LEVEL of the row above into a row inserted inside a grouped span, so
            // the new child already reported level 2 while sitting outside the group's
            // bracket. The plan was right (2 groups, the new row inside one) and this test
            // skipped both writes, so the row was left ungrouped on screen with no error
            // anywhere. The insert path therefore forces the write; a Refresh keeps the
            // skip, which is what stops a no-op pass from re-expanding collapsed groups.
            bool alreadyGrouped = !forceRegroup;
            if (!forceRegroup)
            {
                alreadyGrouped = true;
                foreach (int childRowNumber in group.ChildRowNumbers)
                {
                    if (currentLevels.GetValueOrDefault(childRowNumber) != ChildOutlineLevel)
                    {
                        alreadyGrouped = false;
                        break;
                    }
                }
            }

            if (alreadyGrouped)
            {
                continue;
            }

            if (Group(worksheet, firstWorksheetRow, group.ChildRowNumbers[0], group.ChildRowNumbers[^1]))
            {
                applied++;
                _trace?.Invoke(string.Create(
                    CultureInfo.InvariantCulture,
                    $"gantt.outline group body-rows={group.ChildRowNumbers[0]}-{group.ChildRowNumbers[^1]}"));
            }
        }

        ApplyIndentation(table, plan, bodyRowCount);

        return OutlineGroupOutcome.Ok(applied, ungrouped);
    }

    /// <summary>
    /// Indents each grouped row's <c>Description</c> cell and resets every other row to
    /// zero, in the pass that owns the outline (R5.18i).
    /// </summary>
    /// <param name="table">The Gantt data table.</param>
    /// <param name="plan">The outline plan this pass applied.</param>
    /// <param name="bodyRowCount">How many body rows the table has.</param>
    /// <remarks>
    /// <para>
    /// <b>Why the indent is formatting, not data.</b> Nothing in the table's values moves, so
    /// the reader, the chart and copy/paste are unaffected; only the cell's
    /// <c>IndentLevel</c> changes, which is exactly the control Excel's own "Increase
    /// Indent" writes.
    /// </para>
    /// <para>
    /// <b>Why each row is read before it is written.</b> A Refresh runs on every
    /// chart-affecting edit, and writing an unchanged indent would dirty the workbook for a
    /// pass that changed nothing — the same reason the outline passes skip an
    /// already-grouped span. The read is one property on one cell per body row.
    /// </para>
    /// <para>
    /// <b>Why a missing column is not a refusal.</b> A table without the visible
    /// <c>Description</c> column is a structure the Repair command owns. The outline above
    /// this call has already applied, and indentation is presentation, so the pass reports
    /// what it did and leaves the structure to the command that repairs it.
    /// </para>
    /// </remarks>
    private void ApplyIndentation(Excel.ListObject table, OutlineGroupPlan plan, int bodyRowCount)
    {
        if (bodyRowCount == 0)
        {
            return;
        }

        Excel.Range? column = GetColumnBody(table, IndentColumnName);
        if (column is null)
        {
            return;
        }

        IReadOnlyDictionary<int, int> indents = HierarchyIndentation.Plan(plan);
        int indented = 0;
        int levelled = 0;
        for (int bodyRowNumber = 1; bodyRowNumber <= bodyRowCount; bodyRowNumber++)
        {
            Excel.Range cell = GetCellAt(column, bodyRowNumber);
            int wanted = HierarchyIndentation.IndentFor(indents, bodyRowNumber);
            int current = UnboxOutlineLevel(ReadIndentLevelValue(cell)) ?? 0;
            if (current == wanted || !WriteIndentLevel(cell, wanted))
            {
                continue;
            }

            if (wanted > 0)
            {
                indented++;
            }
            else
            {
                levelled++;
            }
        }

        if (indented == 0 && levelled == 0)
        {
            return;
        }

        _trace?.Invoke(string.Create(
            CultureInfo.InvariantCulture,
            $"gantt.indent indented={indented} reset={levelled}"));
    }

    /// <summary>
    /// The body rows that carry a stale outline group -- they are currently at
    /// <c>ChildOutlineLevel</c> but the plan no longer places them in a group --
    /// and therefore must be cleared before the new groups are written. Rows already
    /// at <c>TopLevelOutlineLevel</c> (parents and unrelated rows) are left alone:
    /// writing level 1 to them would re-evaluate the outline and re-expand every
    /// collapsed group, which is exactly what a Refresh must not do to a user's
    /// collapsed presentation state.
    /// </summary>
    /// <param name="plan">The planned groups.</param>
    /// <param name="bodyRowCount">How many body rows the table has.</param>
    /// <param name="currentLevels">The outline level each body row currently carries.</param>
    /// <returns>The rows to reset, ascending.</returns>
    private static List<int> RowsToReset(OutlineGroupPlan plan, int bodyRowCount, IReadOnlyDictionary<int, int> currentLevels)
    {
        HashSet<int> grouped = [.. plan.Groups.SelectMany(group => group.ChildRowNumbers)];
        return
        [
            .. Enumerable
                .Range(1, bodyRowCount)
                .Where(row => currentLevels.GetValueOrDefault(row) == ChildOutlineLevel
                              && !grouped.Contains(row))
                .Order(),
        ];
    }

    /// <summary>
    /// Collapses a set of ascending rows into contiguous inclusive spans, so a run of
    /// reset rows costs one COM write rather than one per row. A table of N promoted
    /// children is the common shape here, and N round-trips per Refresh is the cost
    /// this pass exists to avoid.
    /// </summary>
    /// <param name="rows">The rows to cover, ascending and without duplicates.</param>
    /// <returns>The contiguous inclusive spans covering every supplied row.</returns>
    internal static IReadOnlyList<(int First, int Last)> ContiguousRanges(IReadOnlyList<int> rows)
    {
        List<(int First, int Last)> ranges = [];
        int index = 0;
        while (index < rows.Count)
        {
            int first = rows[index];
            int last = first;
            index++;
            while (index < rows.Count && rows[index] == last + 1)
            {
                last = rows[index];
                index++;
            }

            ranges.Add((first, last));
        }

        return ranges;
    }

    /// <summary>
    /// Returns an inclusive body-row span to outline level 1, clearing any stale
    /// group across the whole span in one write.
    /// </summary>
    /// <param name="worksheet">The target worksheet.</param>
    /// <param name="firstWorksheetRow">The worksheet row of body row 1.</param>
    /// <param name="firstBodyRow">The first body row of the span.</param>
    /// <param name="lastBodyRow">The last body row of the span.</param>
    /// <returns>Whether the host accepted the write.</returns>
    private bool UngroupRange(
        Excel.Worksheet worksheet,
        int firstWorksheetRow,
        int firstBodyRow,
        int lastBodyRow) =>
        SetOutlineLevel(
            worksheet,
            firstWorksheetRow + firstBodyRow - 1,
            firstWorksheetRow + lastBodyRow - 1,
            TopLevelOutlineLevel);

    /// <summary>
    /// Places the inclusive body-row span at outline level 2, which is what
    /// Excel shows as one collapsible group beneath its level-1 parent.
    /// </summary>
    /// <param name="worksheet">The target worksheet.</param>
    /// <param name="firstWorksheetRow">The worksheet row of body row 1.</param>
    /// <param name="firstChildBodyRow">The first child body row.</param>
    /// <param name="lastChildBodyRow">The last child body row.</param>
    /// <returns>Whether the host accepted the write.</returns>
    /// <remarks>
    /// <b>Why the outline level is written rather than <c>Group</c> being
    /// called.</b> Reflection over the installed
    /// <c>Microsoft.Office.Interop.Excel</c> 16.0.0 (<c>ExcelDna.Interop</c>
    /// 16.0.0) shows <see cref="Excel.Range"/> exposing <c>OutlineLevel</c> as a
    /// read/write <see cref="object"/> property with no index parameters, and
    /// carrying exactly one <c>Group</c>: the four-argument
    /// <c>(Object, Object, Object, Object)</c> form, which is the PivotTable
    /// signature rather than a row-outlining one. Calling it positionally would
    /// send the outline level as a PivotTable start value, so the level is written
    /// directly instead — the available row-outlining operation, with no overload
    /// ambiguity to risk. If a future interop package restores the row-outlining
    /// <c>Group</c> overload, this is the one place to revisit.
    /// <para>
    /// Only the child rows are touched, so the parent's own level and the group's
    /// collapsed/expanded state are preserved. A live probe confirmed a group
    /// written this way collapses under <c>Outline.ShowLevels(1, 1)</c> and that a
    /// collapsed group can still be reset to level 1.
    /// </para>
    /// </remarks>
    private bool Group(Excel.Worksheet worksheet, int firstWorksheetRow, int firstChildBodyRow, int lastChildBodyRow) =>
        SetOutlineLevel(
            worksheet,
            firstWorksheetRow + firstChildBodyRow - 1,
            firstWorksheetRow + lastChildBodyRow - 1,
            ChildOutlineLevel);

    /// <summary>Writes an outline level across an inclusive worksheet row range.</summary>
    /// <param name="worksheet">The target worksheet.</param>
    /// <param name="firstRow">The first worksheet row.</param>
    /// <param name="lastRow">The last worksheet row.</param>
    /// <param name="level">The outline level to write.</param>
    /// <returns>Whether the host accepted the write.</returns>
    private bool SetOutlineLevel(Excel.Worksheet worksheet, int firstRow, int lastRow, int level) =>
        GetRowsRange(worksheet, firstRow, lastRow) is { } range && WriteOutlineLevel(range, level);

    /// <summary>Finds the Gantt worksheet and its table. Test seam over the COM collection indexers.</summary>
    /// <param name="sheets">The workbook's sheet collection.</param>
    /// <param name="worksheet">The resolved worksheet.</param>
    /// <param name="table">The resolved table.</param>
    /// <returns>Whether both were found.</returns>
    /// <remarks>
    /// Iterating <c>Sheets</c> with a <see cref="Excel.Worksheet"/> loop variable would
    /// throw on a workbook carrying a chart sheet: this PIA exposes no <c>Sheet</c>
    /// type, so the collection enumerates as <see cref="object"/> and a chart sheet
    /// cannot be cast. The cast is therefore done per entry and a non-worksheet is
    /// skipped, which is what <c>ExcelGanttTableReader</c> already does. The name
    /// comparison reads <see cref="GanttTableSchema.TableName"/> and is
    /// case-insensitive, because Excel preserves whatever case a table was created
    /// with.
    /// </remarks>
    internal virtual bool TryFindTable(
        Excel.Sheets sheets,
        out Excel.Worksheet? worksheet,
        out Excel.ListObject? table) =>
        TryLocateTable(sheets, out worksheet, out table);

    /// <summary>Locates the chart's table, keeping the uncharted seam for tests.</summary>
    /// <param name="sheets">The workbook's sheet collection.</param>
    /// <param name="chart">The chart to group, or <see langword="null"/> for the first chart.</param>
    /// <param name="worksheet">The owning worksheet, or <see langword="null"/>.</param>
    /// <param name="table">The table, or <see langword="null"/>.</param>
    /// <returns>Whether both were found.</returns>
    private bool TryFindTableFor(
        Excel.Sheets sheets,
        GanttChartRef? chart,
        out Excel.Worksheet? worksheet,
        out Excel.ListObject? table) =>
        chart is null
            ? TryFindTable(sheets, out worksheet, out table)
            : TryLocateTable(sheets, chart, out worksheet, out table);

    /// <summary>Gets a table's data-body range. Test seam over the COM parameterised property.</summary>
    /// <param name="table">The table.</param>
    /// <returns>The body range, or <see langword="null"/> when there is no body.</returns>
    internal virtual Excel.Range? GetTableBody(Excel.ListObject table)
    {
        ArgumentNullException.ThrowIfNull(table);

        return table.DataBodyRange;
    }

    /// <summary>
    /// Reads the body row count. Test seam over the COM parameterised collection.
    /// </summary>
    /// <param name="body">The table's data-body range.</param>
    /// <returns>How many body rows the table has.</returns>
    internal virtual int GetBodyRowCount(Excel.Range body)
    {
        ArgumentNullException.ThrowIfNull(body);

        Excel.Range? rows = body.Rows;
        return rows?.Count ?? 0;
    }

    /// <summary>Reads the worksheet row number of a range's first row. Test seam over <c>Range.Row</c>.</summary>
    /// <param name="range">The range.</param>
    /// <returns>The first worksheet row, or <see langword="null"/> when the host reports none.</returns>
    internal virtual int? ReadFirstWorksheetRow(Excel.Range range)
    {
        ArgumentNullException.ThrowIfNull(range);

        return range.Row is int row ? row : null;
    }

    /// <summary>Resolves an inclusive worksheet row range. Test seam over the range indexer.</summary>
    /// <param name="worksheet">The target worksheet.</param>
    /// <param name="firstRow">The first worksheet row.</param>
    /// <param name="lastRow">The last worksheet row.</param>
    /// <returns>The range, or <see langword="null"/> when the host does not resolve it.</returns>
    /// <remarks>
    /// <para>
    /// The span is named by its whole-row A1 address (<c>"5:7"</c>), which spans
    /// every column of those rows, and it is resolved through the <c>Rows</c>
    /// collection rather than through <c>Worksheet.Range</c>. Both were measured
    /// against a live Excel 16.0 host; see <c>GetRowsRange</c>'s accessor note.
    /// </para>
    /// <para>
    /// <b>Why not <c>Worksheet.Range</c>.</b> Both accessors return a range of
    /// identical shape — a live probe reports <c>Range["5:7"]</c> and
    /// <c>Rows["5:7"]</c> as <c>$5:$7</c>, 3 rows by 16384 columns — yet only the
    /// <c>Rows</c>-sourced range accepts an <c>OutlineLevel</c> write. Setting
    /// <c>OutlineLevel</c> on the <c>Worksheet.Range</c>-sourced range raises
    /// <c>COMException</c> <c>0x800A03EC</c> ("Unable to set the OutlineLevel
    /// property of the Range class") on an unprotected sheet, inside and outside a
    /// <c>ListObject</c>, for a single row and for a multi-row span, in both the
    /// group and ungroup directions. The same range with <c>.EntireRow</c>
    /// applied succeeds, which is why the failure is specific to the accessor
    /// rather than to the span. <c>Worksheet.Rows</c> was therefore the accessor
    /// that both names the intended span and survives the write.
    /// </para>
    /// <para>
    /// The earlier two-integer <c>Rows[first, last]</c> form was a different bug:
    /// that indexer is <c>Item(RowIndex, ColumnIndex)</c>, a single cell at
    /// <c>(first, last)</c>, so a group of several children outlined one cell. The
    /// whole-row address form is what fixes that, and it is retained here.
    /// </para>
    /// </remarks>
    internal virtual Excel.Range? GetRowsRange(Excel.Worksheet worksheet, int firstRow, int lastRow)
    {
        ArgumentNullException.ThrowIfNull(worksheet);

        return worksheet.Rows[RowSpanAddress(firstRow, lastRow)];
    }

    /// <summary>
    /// Formats the whole-row A1 address for an inclusive row span, invariantly and
    /// without a sheet qualifier (the address is resolved against the worksheet it
    /// is read from). <c>"5:7"</c> spans every column of rows 5 through 7.
    /// </summary>
    /// <param name="firstRow">The first worksheet row.</param>
    /// <param name="lastRow">The last worksheet row.</param>
    /// <returns>The row-span address.</returns>
    internal static string RowSpanAddress(int firstRow, int lastRow) =>
        string.Create(CultureInfo.InvariantCulture, $"{firstRow}:{lastRow}");

    /// <summary>
    /// Reads the outline level of a single row range: the raw boxed
    /// value from <see cref="ReadOutlineLevelValue"/>, unboxed by
    /// <see cref="UnboxOutlineLevel"/>.
    /// </summary>
    internal int? ReadOutlineLevel(Excel.Range range)
    {
        ArgumentNullException.ThrowIfNull(range);
        return UnboxOutlineLevel(ReadOutlineLevelValue(range));
    }

    /// <summary>
    /// Reads the outline level exactly as the host boxed it. The COM
    /// <c>OutlineLevel</c> property is <c>Object</c>-typed in the PIA,
    /// so the value arrives as a Variant whose boxed runtime type the
    /// host chooses; contract tests override this seam to return known
    /// levels.
    /// </summary>
    internal virtual object? ReadOutlineLevelValue(Excel.Range range)
    {
        ArgumentNullException.ThrowIfNull(range);
        return range.OutlineLevel;
    }

    /// <summary>
    /// Unboxes an outline level the host returned as a Variant.
    /// </summary>
    /// <returns>
    /// The level the Variant carries, or <see langword="null"/> when the
    /// value is not a whole number in a shape this list covers.
    /// </returns>
    /// <remarks>
    /// The level is a whole number, but <c>OutlineLevel</c> is
    /// <c>Object</c>-typed in the interop assembly and the host's Variant
    /// marshaling picks the boxed runtime type: a boxed <see cref="int"/>
    /// is the common shape, while other hosts box the same value as a
    /// <see cref="short"/>, <see cref="long"/>, <see cref="double"/>,
    /// or <see cref="decimal"/>.
    /// </remarks>
    internal static int? UnboxOutlineLevel(object? boxed) => boxed switch
    {
        int value => value,
        short value => value,
        long value => (int)value,
        double value => (int)value,
        decimal value => (int)value,
        _ => null,
    };

    /// <summary>
    /// Writes an outline level to a row range. Test seam over the COM
    /// <c>Range.OutlineLevel</c> setter, which is <c>Object</c>-typed.
    /// </summary>
    /// <param name="range">The rows to write.</param>
    /// <param name="level">The outline level to write.</param>
    /// <returns>Whether the host accepted the write.</returns>
    /// <remarks>
    /// The value is boxed as <see cref="int"/> because <c>OutlineLevel</c> is
    /// <c>Object</c> in the interop assembly. The real write is exercised by the
    /// tagged live-Office integration test; a contract test can only observe that
    /// this seam is reached with the intended level.
    /// </remarks>
    internal virtual bool WriteOutlineLevel(Excel.Range range, int level)
    {
        ArgumentNullException.ThrowIfNull(range);

        range.OutlineLevel = level;
        return true;
    }

    /// <summary>
    /// Resolves a list column's data body by its display name, so the indent is addressed
    /// by name rather than by position. Test seam over the <c>ListColumns</c> collection,
    /// the <c>ListColumn.Name</c> and <c>ListColumn.DataBodyRange</c> reads.
    /// </summary>
    /// <param name="table">The table to search.</param>
    /// <param name="columnName">The exact, case-sensitive column display name.</param>
    /// <returns>The column's body range, or <see langword="null"/> when it is absent or empty.</returns>
    internal virtual Excel.Range? GetColumnBody(Excel.ListObject table, string columnName)
    {
        ArgumentNullException.ThrowIfNull(table);

        Excel.ListColumns columns = table.ListColumns;
        int count = columns.Count;
        for (int index = 1; index <= count; index++)
        {
            Excel.ListColumn column = columns[index];
            if (column is not null
                && string.Equals(column.Name, columnName, StringComparison.Ordinal))
            {
                return column.DataBodyRange;
            }
        }

        return null;
    }

    /// <summary>
    /// Returns the cell at a one-based row offset inside a single-column range. Test seam
    /// over the parameterised <c>Range.Cells</c> property.
    /// </summary>
    /// <param name="column">The single-column body range.</param>
    /// <param name="index">The one-based body row.</param>
    /// <returns>The cell range.</returns>
    internal virtual Excel.Range GetCellAt(Excel.Range column, int index)
    {
        ArgumentNullException.ThrowIfNull(column);

        return column.Cells[index];
    }

    /// <summary>
    /// Reads a cell's <c>IndentLevel</c>. The property is Variant-typed in the interop
    /// assembly, so the value is unboxed by <see cref="UnboxOutlineLevel"/>; contract tests
    /// override this seam to supply known levels.
    /// </summary>
    /// <param name="cell">The cell to read.</param>
    /// <returns>The indent the host reports, boxed.</returns>
    internal virtual object? ReadIndentLevelValue(Excel.Range cell)
    {
        ArgumentNullException.ThrowIfNull(cell);

        return cell.IndentLevel;
    }

    /// <summary>Writes a cell's <c>IndentLevel</c>. Test seam over the Variant-typed setter.</summary>
    /// <param name="cell">The cell to write.</param>
    /// <param name="level">The indent level to write.</param>
    /// <returns>Whether the host accepted the write.</returns>
    internal virtual bool WriteIndentLevel(Excel.Range cell, int level)
    {
        ArgumentNullException.ThrowIfNull(cell);

        cell.IndentLevel = level;
        return true;
    }
}
