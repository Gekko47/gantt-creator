namespace GanttCreator.Core.Tests;

/// <summary>
/// ADR-0078 D4: the resolution rules behind the chart locator.
/// </summary>
/// <remarks>
/// The Office adapter only enumerates; every rule below is pure, so these tests are the locator's real
/// contract. Every case derives its names from the contract's own generator.
/// </remarks>
public class GanttChartResolutionTests
{
    private static string Sheet(int ordinal) =>
        GanttWorkbookContract.GanttSheetLabel + (ordinal == 1 ? string.Empty : " (" + ordinal + ")");

    private static GanttChartId Id(string seed) =>
        GanttChartId.Parse("C-" + seed.PadRight(32, '0')[..32]);

    private static GanttChartObservation Observation(int ordinal, GanttChartId? id = null) =>
        new(Sheet(ordinal), GanttChartContract.TableNameForOrdinal(ordinal), id ?? GanttChartId.Default);

    [Fact]
    public void An_empty_workbook_has_no_charts() =>
        Assert.Empty(GanttChartResolution.Resolve([]));

    [Fact]
    public void Charts_are_ordered_by_table_ordinal()
    {
        IReadOnlyList<GanttChartRef> charts = GanttChartResolution.Resolve(
            [Observation(3), Observation(1), Observation(2)]);

        Assert.Equal(
            [
                GanttChartContract.TableNameForOrdinal(1),
                GanttChartContract.TableNameForOrdinal(2),
                GanttChartContract.TableNameForOrdinal(3),
            ],
            charts.Select(chart => chart.DataTableName));
    }

    [Fact]
    public void Equal_ordinals_are_ordered_by_sheet_name()
    {
        GanttChartObservation beta = new("Gantt Data Beta", GanttTableSchema.TableName, GanttChartId.Default);
        GanttChartObservation alpha = new("Gantt Data Alpha", GanttTableSchema.TableName, GanttChartId.Default);

        IReadOnlyList<GanttChartRef> charts = GanttChartResolution.Resolve([beta, alpha]);

        Assert.Equal(["Gantt Data Alpha", "Gantt Data Beta"], charts.Select(chart => chart.SheetName));
    }

    [Fact]
    public void A_stored_identity_is_carried_through()
    {
        GanttChartId id = Id("1");

        IReadOnlyList<GanttChartRef> charts = GanttChartResolution.Resolve([Observation(2, id)]);

        _ = Assert.Single(charts);
        Assert.Equal(id, charts[0].Id);
        Assert.False(charts[0].IsDefault);
    }

    /// <summary>
    /// C0: a chart whose sheet stores no identity is still a real reference, and the active sheet
    /// resolves it. This is the fact the rest of the plan builds on — "null means the first chart" is
    /// replaced by a reference whose id is <see cref="GanttChartId.Default"/>.
    /// </summary>
    [Fact]
    public void A_chart_without_a_stored_identity_resolves_to_the_default_chart()
    {
        IReadOnlyList<GanttChartRef> charts = GanttChartResolution.Resolve([Observation(1)]);

        GanttChartRef chart = Assert.Single(charts);
        Assert.True(chart.Id.IsDefault);
        Assert.Equal(chart, GanttChartResolution.FindActive(charts, Sheet(1)));
    }

    [Fact]
    public void A_foreign_table_is_refused()
    {
        GanttChartObservation foreign = new("Sheet1", "SomeOtherTable", GanttChartId.Default);

        _ = Assert.Throws<ArgumentException>(() => GanttChartResolution.Resolve([foreign]));
    }

    [Fact]
    public void A_null_sequence_is_refused() =>
        Assert.Throws<ArgumentNullException>(() => GanttChartResolution.Resolve(null!));

    [Fact]
    public void A_null_observation_is_refused()
    {
        IEnumerable<GanttChartObservation> observations = [null!];

        _ = Assert.Throws<ArgumentNullException>(() => GanttChartResolution.Resolve(observations));
    }

    [Fact]
    public void A_sheet_names_its_chart()
    {
        IReadOnlyList<GanttChartRef> charts = GanttChartResolution.Resolve([Observation(1), Observation(2)]);

        Assert.Equal(
            GanttChartContract.TableNameForOrdinal(2),
            GanttChartResolution.FindForSheet(charts, Sheet(2))!.DataTableName);
    }

    [Fact]
    public void A_sheet_name_matches_case_insensitively()
    {
        IReadOnlyList<GanttChartRef> charts = GanttChartResolution.Resolve([Observation(2)]);

        Assert.NotNull(GanttChartResolution.FindForSheet(charts, Sheet(2).ToUpperInvariant()));
    }

    [Theory]
    [InlineData(null)]
    [InlineData("")]
    [InlineData("   ")]
    [InlineData("Unrelated")]
    public void An_unnamed_sheet_names_no_chart(string? sheetName)
    {
        IReadOnlyList<GanttChartRef> charts = GanttChartResolution.Resolve([Observation(1)]);

        Assert.Null(GanttChartResolution.FindForSheet(charts, sheetName));
    }

    [Fact]
    public void The_active_sheet_wins_among_several()
    {
        IReadOnlyList<GanttChartRef> charts = GanttChartResolution.Resolve([Observation(1), Observation(2)]);

        Assert.Equal(
            GanttChartContract.TableNameForOrdinal(1),
            GanttChartResolution.FindActive(charts, Sheet(1))!.DataTableName);
    }

    /// <summary>
    /// A non-chart sheet resolves NO chart, even when the workbook has exactly one. The old
    /// "only chart" fallback let a row command on a blank sheet edit — and activate — a chart the
    /// user was not looking at (owner report 2026-11-30).
    /// </summary>
    [Theory]
    [InlineData("Some Other Sheet")]
    [InlineData(null)]
    public void A_single_chart_is_not_active_from_an_unrelated_sheet(string? sheetName)
    {
        IReadOnlyList<GanttChartRef> charts = GanttChartResolution.Resolve([Observation(2)]);

        Assert.Null(GanttChartResolution.FindActive(charts, sheetName));
    }

    [Fact]
    public void A_single_chart_is_active_from_its_own_sheet()
    {
        IReadOnlyList<GanttChartRef> charts = GanttChartResolution.Resolve([Observation(2)]);

        Assert.NotNull(GanttChartResolution.FindActive(charts, Sheet(2)));
    }

    [Fact]
    public void Several_charts_with_no_active_one_refuse()
    {
        IReadOnlyList<GanttChartRef> charts = GanttChartResolution.Resolve([Observation(1), Observation(2)]);

        Assert.Null(GanttChartResolution.FindActive(charts, "Some Other Sheet"));
        Assert.Null(GanttChartResolution.FindActive(charts, null));
    }

    [Fact]
    public void No_charts_means_no_active_chart()
    {
        Assert.Null(GanttChartResolution.FindActive([], "Gantt Data"));
        Assert.Null(GanttChartResolution.FindActive([], null));
    }

    [Fact]
    public void No_requested_chart_matches_any_sheet_and_table() =>
        Assert.True(GanttChartResolution.Matches(null, "Anything", "AnyTable"));

    [Fact]
    public void The_requested_chart_matches_its_own_sheet_and_table()
    {
        GanttChartRef chart = new(GanttChartId.Default, Sheet(2), GanttChartContract.TableNameForOrdinal(2));

        Assert.True(GanttChartResolution.Matches(chart, Sheet(2), GanttChartContract.TableNameForOrdinal(2)));
    }

    [Fact]
    public void The_match_ignores_case_because_Excel_preserves_it()
    {
        GanttChartRef chart = new(GanttChartId.Default, Sheet(2), GanttChartContract.TableNameForOrdinal(2));

        Assert.True(GanttChartResolution.Matches(
            chart,
            Sheet(2).ToUpperInvariant(),
            GanttChartContract.TableNameForOrdinal(2).ToUpperInvariant()));
    }

    /// <summary>
    /// A renamed sheet still names its chart: the table is the identity (plan §15 R10).
    /// </summary>
    /// <remarks>
    /// The sheet name is cosmetic — a user can rename a worksheet at any time — so requiring it alongside
    /// the table name meant a chart captured before a rename stopped resolving at the first filter: the pass
    /// refused with "table missing" while the table sat under a new sheet name. A contract table name encodes
    /// the chart's ordinal and is unique in a workbook, so it alone identifies the chart. A different table
    /// still refuses, which the fact below pins.
    /// </remarks>
    [Fact]
    public void A_renamed_sheet_still_matches_its_chart_by_table()
    {
        GanttChartRef chart = new(GanttChartId.Default, Sheet(2), GanttChartContract.TableNameForOrdinal(2));

        Assert.True(GanttChartResolution.Matches(chart, "Schedule", GanttChartContract.TableNameForOrdinal(2)));
    }

    [Fact]
    public void Another_charts_table_is_not_a_match()
    {
        GanttChartRef chart = new(GanttChartId.Default, Sheet(2), GanttChartContract.TableNameForOrdinal(2));

        Assert.False(GanttChartResolution.Matches(chart, Sheet(2), GanttChartContract.TableNameForOrdinal(1)));
    }
}
