using GanttCreator.Core;

namespace GanttCreator.AddIn.Tests;

public sealed class PasteUndoSessionTests
{
    private static readonly GanttChartRef _chart = new(
        GanttChartId.Default,
        "Gantt Data",
        GanttTableSchema.TableName);

    [Fact]
    public void An_empty_session_reports_unavailable()
    {
        PasteUndoSession session = new();

        Assert.False(session.IsAvailableFor(_chart));
        Assert.False(session.TryGet(_chart, out IReadOnlyList<GanttRowId> ids));
        Assert.Empty(ids);
    }

    [Fact]
    public void Arming_stores_the_ids_for_the_same_chart()
    {
        PasteUndoSession session = new();
        GanttRowId first = GanttRowId.New();
        GanttRowId second = GanttRowId.New();

        session.Arm(_chart, [first, second]);

        Assert.True(session.IsAvailableFor(_chart));
        Assert.True(session.TryGet(_chart, out IReadOnlyList<GanttRowId> ids));
        Assert.Equal([first, second], ids);
    }

    [Fact]
    public void A_different_chart_reports_nothing_to_undo()
    {
        // The ribbon asks this to decide whether Undo paste is enabled, so switching to a chart
        // with nothing armed must answer false rather than leaving the button live until it
        // refuses. This is the owner's 2026-12-05 report: the button stayed enabled on every sheet.
        PasteUndoSession session = new();
        session.Arm(_chart, [GanttRowId.New()]);

        GanttChartRef other = new(
            GanttChartId.New(),
            "Gantt Data (2)",
            GanttTableSchema.TableName + "_2");

        Assert.False(session.TryGet(other, out _));
        Assert.False(session.IsAvailableFor(other));
        Assert.True(session.IsAvailableFor(_chart));
        Assert.False(session.IsAvailableFor(chart: null));
    }

    [Fact]
    public void A_renamed_sheet_keeps_undo_available_for_the_same_chart_id()
    {
        GanttChartRef renamed = new(
            _chart.Id,
            "Renamed schedule",
            GanttTableSchema.TableName);

        PasteUndoSession session = new();
        GanttRowId id = GanttRowId.New();
        session.Arm(_chart, [id]);

        Assert.True(session.TryGet(renamed, out IReadOnlyList<GanttRowId> ids));
        Assert.Equal<GanttRowId>([id], ids);
    }

    [Fact]
    public void Arming_with_no_rows_disarms_the_session()
    {
        PasteUndoSession session = new();
        session.Arm(_chart, [GanttRowId.New()]);

        session.Arm(_chart, []);

        Assert.False(session.IsAvailableFor(_chart));
    }

    [Fact]
    public void Clearing_disarms_the_session()
    {
        PasteUndoSession session = new();
        session.Arm(_chart, [GanttRowId.New()]);

        session.Clear();

        Assert.False(session.IsAvailableFor(_chart));
    }
}
