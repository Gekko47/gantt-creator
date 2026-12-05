using System.Reflection;
using GanttCreator.Core;
using GanttCreator.Office;

namespace GanttCreator.AddIn.Tests;

// This file names GanttRibbon (the Undo paste enable table), which can reach the process-wide
// diagnostics singletons, so the ribbon-collection guard requires the serialised collection.
[Collection("diagnostics-service")]
public sealed class UndoPasteCommandTests
{
    private static readonly GanttChartRef _chart = new(
        GanttChartId.Default,
        "Gantt Data",
        GanttTableSchema.TableName);

    [Theory]
    [InlineData(RibbonControlIds.UndoPaste, true, true)]
    [InlineData(RibbonControlIds.UndoPaste, false, false)]
    [InlineData("btnSomeOtherControl", true, false)]
    public void Undo_paste_is_enabled_only_with_something_to_undo_on_this_chart(
        string controlId,
        bool available,
        bool expected)
    {
        // The availability answer now comes from the chart-aware session query, so switching to a
        // chart with nothing armed disables the button on the invalidation the sheet switch causes.
        Assert.Equal(expected, GanttRibbon.GetUndoPasteEnabled(controlId, available));
    }

    [Fact]
    public void The_ctrl_z_macro_name_matches_its_attributed_method()
    {
        // Excel resolves a macro by its registered procedure name and an ExcelCommand with no
        // explicit name registers the METHOD's name, so the constant the probe and any future
        // OnUndo registration name must be the method itself. The first spike run failed because
        // the probe named a different string than the method, not because Excel refused.
        Assert.Equal(CtrlZUndoPasteMacro.ProcedureName, nameof(CtrlZUndoPasteMacro.GanttCreatorUndoPaste));
        Assert.Equal("GanttCreatorUndoPaste", CtrlZUndoPasteMacro.ProcedureName);

        MethodInfo? method = typeof(CtrlZUndoPasteMacro).GetMethod(
            CtrlZUndoPasteMacro.ProcedureName,
            BindingFlags.Public | BindingFlags.Static);
        Assert.NotNull(method);
        Assert.Empty(method.GetParameters());
    }

    [Fact]
    public void A_successful_undo_deletes_clears_the_session_and_refreshes()
    {
        PasteUndoSession session = new();
        GanttRowId first = GanttRowId.New();
        GanttRowId second = GanttRowId.New();
        session.Arm(_chart, [first, second]);
        FakeDeleter deleter = new(RowBatchDeleteOutcome.Ok(2, 3));
        FakeSelector selector = new();
        List<string> statuses = [];
        int refreshes = 0;
        int ribbons = 0;

        UndoPasteCommand.Run(
            session,
            deleter,
            selector,
            _chart,
            _ => { },
            statuses.Add,
            () => refreshes++,
            () => ribbons++);

        Assert.Equal<GanttRowId>([first, second], deleter.LastIds);
        Assert.False(session.IsAvailableFor(_chart));
        _ = Assert.Single(statuses);
        Assert.Equal(1, refreshes);
        Assert.Equal(1, ribbons);
        Assert.Equal(2, selector.LastBodyIndex);
    }

    [Fact]
    public void An_empty_session_refuses_without_deleting()
    {
        PasteUndoSession session = new();
        FakeDeleter deleter = new(RowBatchDeleteOutcome.Ok(1, 1));
        List<string> presented = [];
        int refreshes = 0;

        UndoPasteCommand.Run(
            session,
            deleter,
            null,
            _chart,
            presented.Add,
            _ => { },
            () => refreshes++);

        Assert.Empty(deleter.Calls);
        Assert.Contains(
            presented,
            message => message == UndoPasteCommand.UndoUnavailableMessage);
        Assert.Equal(0, refreshes);
    }

    [Fact]
    public void A_chart_mismatch_refuses_and_keeps_the_session_armed()
    {
        PasteUndoSession session = new();
        session.Arm(_chart, [GanttRowId.New()]);
        FakeDeleter deleter = new(RowBatchDeleteOutcome.Ok(1, 1));
        List<string> presented = [];
        GanttChartRef other = new(
            GanttChartId.New(),
            "Gantt Data (2)",
            GanttTableSchema.TableName + "_2");

        UndoPasteCommand.Run(
            session,
            deleter,
            null,
            other,
            presented.Add,
            _ => { },
            () => { });

        Assert.Empty(deleter.Calls);
        Assert.True(session.IsAvailableFor(_chart));
        Assert.Contains(
            presented,
            message => message == UndoPasteCommand.UndoUnavailableMessage);
    }

    [Fact]
    public void A_refused_delete_reports_the_reason_and_keeps_the_session_armed()
    {
        PasteUndoSession session = new();
        session.Arm(_chart, [GanttRowId.New()]);
        FakeDeleter deleter = new(
            RowBatchDeleteOutcome.Refused(RowBatchDeleteRefusalReason.RowsMoved));
        List<string> presented = [];
        int refreshes = 0;

        UndoPasteCommand.Run(
            session,
            deleter,
            null,
            _chart,
            presented.Add,
            _ => { },
            () => refreshes++);

        Assert.True(session.IsAvailableFor(_chart));
        Assert.Equal(0, refreshes);
        Assert.Contains(
            presented,
            message => message == UndoPasteCommand.Translate(deleter.Outcome));
    }

    [Fact]
    public void Every_refusal_reason_has_a_sentence()
    {
        foreach (RowBatchDeleteRefusalReason reason in Enum.GetValues<RowBatchDeleteRefusalReason>())
        {
            string sentence = UndoPasteCommand.Translate(
                RowBatchDeleteOutcome.Refused(reason));

            Assert.False(string.IsNullOrWhiteSpace(sentence));
            Assert.EndsWith(".", sentence, StringComparison.Ordinal);
        }
    }

    private sealed class FakeDeleter(RowBatchDeleteOutcome outcome) : IRowBatchDeleter
    {
        public List<string> Calls { get; } = [];

        public IReadOnlyList<GanttRowId> LastIds { get; private set; } = [];

        public RowBatchDeleteOutcome Outcome { get; } = outcome;

        public RowBatchDeleteOutcome RemoveRows(
            IReadOnlyList<GanttRowId> ids,
            GanttChartRef? chart = null)
        {
            Calls.Add("delete");
            LastIds = ids;
            return Outcome;
        }
    }

    private sealed class FakeSelector : IInsertedRowSelector
    {
        public int? LastBodyIndex { get; private set; }

        public void SelectBodyRow(int bodyIndex, GanttChartRef? chart = null) =>
            LastBodyIndex = bodyIndex;

        public void SelectBodyCell(int bodyIndex, GanttChartRef? chart = null) =>
            LastBodyIndex = bodyIndex;
    }
}
