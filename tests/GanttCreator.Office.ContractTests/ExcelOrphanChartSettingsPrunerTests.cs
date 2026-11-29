using GanttCreator.Core;
using GanttCreator.Office;
using Moq;

namespace GanttCreator.Office.ContractTests;

/// <summary>
/// The confirmed orphan prune's decisions (ADR-0078 D11): which ids count as orphaned, that both the
/// rows and the highlight name go, and that a refusal stops the pass.
/// </summary>
public sealed class ExcelOrphanChartSettingsPrunerTests
{
    [Fact]
    public void Prune_refuses_when_the_guard_sees_no_workbook()
    {
        var guard = new Mock<IWorksheetProtectionGuard>();
        _ = guard.Setup(g => g.Query()).Returns(ProtectionGuardOutcome.NoActiveWorkbook);

        OrphanChartSettingsPruneOutcome outcome = new ExcelOrphanChartSettingsPruner(
            null, protectionGuard: guard.Object).Prune();

        Assert.Equal(OrphanChartSettingsPruneRefusal.NoActiveWorkbook, outcome.Refusal);
    }

    [Fact]
    public void Prune_does_nothing_when_the_workbook_has_no_overrides()
    {
        Harness harness = new(settings: []);

        OrphanChartSettingsPruneOutcome outcome = harness.Prune();

        Assert.True(outcome.Succeeded);
        Assert.Equal(0, outcome.PrunedCount);
        harness.Writer.Verify(
            w => w.WriteChartSettings(It.IsAny<GanttChartId>(), It.IsAny<IReadOnlyDictionary<string, string?>>()),
            Times.Never);
    }

    /// <summary>
    /// An orphan's rows are removed through the scoped writer and its highlight name is deleted in the
    /// same pass, which is the owner's 2026-11-29 decision.
    /// </summary>
    [Fact]
    public void Prune_removes_an_orphans_rows_and_its_highlight_name()
    {
        GanttChartId orphan = GanttChartId.New();
        Harness harness = new(settings: [orphan], charts: []);

        OrphanChartSettingsPruneOutcome outcome = harness.Prune();

        Assert.Equal(1, outcome.PrunedCount);
        harness.Writer.Verify(
            w => w.WriteChartSettings(
                orphan,
                It.Is<IReadOnlyDictionary<string, string?>>(map => map.Count == 0)),
            Times.Once);
        Assert.Equal([orphan], harness.NamesDeleted);
    }

    [Fact]
    public void Prune_leaves_a_chart_a_sheet_carries_alone()
    {
        GanttChartId live = GanttChartId.New();
        Harness harness = new(
            settings: [live],
            charts: [new GanttChartRef(live, "Gantt 2", "tblGanttData_2")]);

        OrphanChartSettingsPruneOutcome outcome = harness.Prune();

        Assert.True(outcome.Succeeded);
        Assert.Equal(0, outcome.PrunedCount);
        Assert.Empty(harness.NamesDeleted);
    }

    [Fact]
    public void Prune_refuses_when_the_settings_write_is_refused()
    {
        GanttChartId orphan = GanttChartId.New();
        Harness harness = new(settings: [orphan], charts: []);
        _ = harness.Writer.Setup(w => w.WriteChartSettings(
                It.IsAny<GanttChartId>(),
                It.IsAny<IReadOnlyDictionary<string, string?>>()))
            .Returns(ConfigWriteOutcome.Refused(ConfigWriteRefusalReason.TargetProtected));

        OrphanChartSettingsPruneOutcome outcome = harness.Prune();

        Assert.Equal(OrphanChartSettingsPruneRefusal.WriteFailed, outcome.Refusal);
    }

    private sealed class Harness
    {
        private readonly GanttChartId[] _settings;
        private readonly GanttChartRef[] _charts;

        internal Harness(IReadOnlyList<GanttChartId> settings, IReadOnlyList<GanttChartRef>? charts = null)
        {
            _settings = [.. settings];
            _charts = [.. charts ?? []];

            var guard = new Mock<IWorksheetProtectionGuard>();
            _ = guard.Setup(g => g.Query()).Returns(ProtectionGuardOutcome.NotProtected);
            Guard = guard;

            Dictionary<GanttChartId, IReadOnlyDictionary<string, string>> overrides = [];
            foreach (GanttChartId id in _settings)
            {
                overrides[id] = new Dictionary<string, string>(StringComparer.Ordinal);
            }

            var reader = new Mock<IConfigCatalogueReader>();
            _ = reader.Setup(r => r.Read()).Returns(
                ConfigReadOutcome.Ok(
                    "wb",
                    new Dictionary<string, string>(StringComparer.Ordinal),
                    GanttStyleRegistry.Empty,
                    new Dictionary<string, double>(StringComparer.Ordinal))
                with
                { ChartSettings = overrides });
            Reader = reader;

            var writer = new Mock<IConfigCatalogueWriter>();
            _ = writer.Setup(w => w.WriteChartSettings(
                    It.IsAny<GanttChartId>(),
                    It.IsAny<IReadOnlyDictionary<string, string?>>()))
                .Returns(ConfigWriteOutcome.Ok());
            Writer = writer;

            var locator = new Mock<IGanttChartLocator>();
            _ = locator.Setup(l => l.FindAllCharts()).Returns(_charts);
            Locator = locator;
        }

        internal Mock<IWorksheetProtectionGuard> Guard { get; }

        internal Mock<IConfigCatalogueReader> Reader { get; }

        internal Mock<IConfigCatalogueWriter> Writer { get; }

        internal Mock<IGanttChartLocator> Locator { get; }

        internal List<GanttChartId> NamesDeleted { get; } = [];

        internal OrphanChartSettingsPruneOutcome Prune() => new TestablePruner(this).Prune();
    }

    private sealed class TestablePruner(Harness harness)
        : ExcelOrphanChartSettingsPruner(
            null,
            harness.Locator.Object,
            harness.Reader.Object,
            harness.Writer.Object,
            harness.Guard.Object)
    {
        internal override bool DeleteHighlightName(GanttChartId chartId)
        {
            harness.NamesDeleted.Add(chartId);
            return true;
        }
    }
}
