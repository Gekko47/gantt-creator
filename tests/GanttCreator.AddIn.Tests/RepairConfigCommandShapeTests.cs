using GanttCreator.Core;
using GanttCreator.Core.ConfigIntegrity;
using GanttCreator.Office;
using Moq;

namespace GanttCreator.AddIn.Tests;

/// <summary>
/// R9.4 Option C at the command boundary: the full integrity outcome is computed before any
/// mutation, any Refuse finding performs zero config and shape mutations, duplicates alone do
/// not block the repair, and only a proven duplicate reaches the shape-deletion port.
/// </summary>
[Collection("diagnostics-service")]
public sealed class RepairConfigCommandShapeTests
{
    private const string Survivor = "1:Bar";
    private const string Duplicate = "1:Bar (2)";
    private static readonly string _survivorTag = ShapeOwnershipTag.ForPrimitiveId(Survivor);

    private static ShapeOwnershipObservation Surviving() => new(Survivor, _survivorTag, 1);

    private static ShapeOwnershipObservation Copied(string name = Duplicate) =>
        new(name, _survivorTag, 2);

    private static ConfigIntegrityFinding DamagedFinding(string name) =>
        new(
            ConfigIntegrityFindingKind.OwnedShapeWithoutValidTag,
            "damaged",
            ShapeName: name);

    private static ConfigIntegrityCheckOutcome Check(
        IReadOnlyList<ConfigIntegrityFinding>? findings = null,
        IReadOnlyList<ShapeOwnershipObservation>? observations = null) =>
        ConfigIntegrityCheckOutcome.Ok(findings ?? [], observations);

    private static HashSet<string> Scene(params string[] names) =>
        new(names, StringComparer.Ordinal);

    private static Mock<IConfigRepairer> NoOpRepairer(bool expectedConfirmation = true)
    {
        var repairer = new Mock<IConfigRepairer>();
        _ = repairer.Setup(r => r.Repair(It.IsAny<ConfigIntegrityPlan>(), expectedConfirmation))
            .Returns(ConfigRepairOutcome.Ok(0, 0, 0));
        return repairer;
    }

    private static ConfigIntegrityCheckOutcome DuplicateOnly() =>
        Check([DamagedFinding(Duplicate)], [Surviving(), Copied()]);

    [Fact]
    public void A_refused_configuration_plan_stops_before_any_shape_call()
    {
        var checker = new Mock<IConfigIntegrityChecker>();
        _ = checker.Setup(c => c.Check()).Returns(
            Check(
                [
                    DamagedFinding(Duplicate),
                    new ConfigIntegrityFinding(ConfigIntegrityFindingKind.SecondHelperSheet, "extra"),
                ],
                [Surviving(), Copied()]));
        var repairer = new Mock<IConfigRepairer>(MockBehavior.Strict);
        var port = new Mock<IShapeWritePort>(MockBehavior.Strict);
        var messages = new List<string>();
        int confirmations = 0;

        RepairConfigCommand.Run(
            checker.Object,
            repairer.Object,
            _ => { confirmations++; return true; },
            messages.Add,
            shapeWriter: port.Object,
            currentScenePrimitiveIds: () => Scene(Survivor));

        Assert.Contains("1 refused", Assert.Single(messages), StringComparison.Ordinal);
        Assert.Equal(0, confirmations);
        repairer.Verify(r => r.Repair(It.IsAny<ConfigIntegrityPlan>(), It.IsAny<bool>()), Times.Never);
        port.Verify(
            p => p.DeleteDuplicateOwnedShape(
                It.IsAny<int>(),
                It.IsAny<int>(),
                It.IsAny<string>(),
                It.IsAny<string>()),
            Times.Never);
    }

    [Fact]
    public void A_declined_confirmation_stops_before_any_shape_call()
    {
        var checker = new Mock<IConfigIntegrityChecker>();
        _ = checker.Setup(c => c.Check()).Returns(DuplicateOnly());
        var repairer = NoOpRepairer(expectedConfirmation: false);
        var port = new Mock<IShapeWritePort>(MockBehavior.Strict);
        var messages = new List<string>();
        var confirmations = new List<string>();

        RepairConfigCommand.Run(
            checker.Object,
            repairer.Object,
            text => { confirmations.Add(text); return false; },
            messages.Add,
            shapeWriter: port.Object,
            currentScenePrimitiveIds: () => Scene(Survivor));

        Assert.Contains(
            "remove 1 duplicated chart shape(s)",
            Assert.Single(confirmations),
            StringComparison.Ordinal);
        repairer.Verify(r => r.Repair(It.IsAny<ConfigIntegrityPlan>(), false), Times.Once);
        port.Verify(
            p => p.DeleteDuplicateOwnedShape(
                It.IsAny<int>(),
                It.IsAny<int>(),
                It.IsAny<string>(),
                It.IsAny<string>()),
            Times.Never);
    }

    [Fact]
    public void A_confirmed_duplicate_is_deleted_then_the_summary_names_it()
    {
        var checker = new Mock<IConfigIntegrityChecker>();
        _ = checker.Setup(c => c.Check()).Returns(DuplicateOnly());
        var repairer = NoOpRepairer();
        var port = new Mock<IShapeWritePort>();
        _ = port.Setup(p => p.DeleteDuplicateOwnedShape(2, 1, Survivor, _survivorTag))
            .Returns(ShapeWriteOutcome.Ok());
        var messages = new List<string>();
        int refreshes = 0;

        RepairConfigCommand.Run(
            checker.Object,
            repairer.Object,
            _ => true,
            messages.Add,
            onChanged: () => refreshes++,
            shapeWriter: port.Object,
            currentScenePrimitiveIds: () => Scene(Survivor));

        port.Verify(p => p.DeleteDuplicateOwnedShape(2, 1, Survivor, _survivorTag), Times.Once);
        Assert.Contains(
            "1 duplicate chart shape(s) removed.",
            Assert.Single(messages),
            StringComparison.Ordinal);

        // A duplicate delete is not a configuration change and schedules no refresh.
        Assert.Equal(0, refreshes);
    }

    [Fact]
    public void Duplicates_alone_do_not_block_the_repair()
    {
        var checker = new Mock<IConfigIntegrityChecker>();
        _ = checker.Setup(c => c.Check()).Returns(DuplicateOnly());
        ConfigIntegrityPlan? captured = null;
        var repairer = new Mock<IConfigRepairer>();
        _ = repairer.Setup(r => r.Repair(It.IsAny<ConfigIntegrityPlan>(), true))
            .Callback<ConfigIntegrityPlan, bool>((plan, _) => captured = plan)
            .Returns(ConfigRepairOutcome.Ok(0, 0, 0));
        var port = new Mock<IShapeWritePort>();
        _ = port.Setup(p => p.DeleteDuplicateOwnedShape(2, 1, Survivor, _survivorTag))
            .Returns(ShapeWriteOutcome.Ok());

        RepairConfigCommand.Run(
            checker.Object,
            repairer.Object,
            _ => true,
            _ => { },
            shapeWriter: port.Object,
            currentScenePrimitiveIds: () => Scene(Survivor));

        Assert.NotNull(captured);
        Assert.Empty(captured.RefusedFindings);
        ConfigIntegrityFinding duplicate = Assert.Single(captured.RepairableFindings);
        Assert.Equal(Duplicate, duplicate.ShapeName);
        port.Verify(p => p.DeleteDuplicateOwnedShape(2, 1, Survivor, _survivorTag), Times.Once);
    }

    [Fact]
    public void A_missing_tag_finding_keeps_the_existing_refuse_path()
    {
        var checker = new Mock<IConfigIntegrityChecker>();
        _ = checker.Setup(c => c.Check()).Returns(
            Check([DamagedFinding(Duplicate)], [new ShapeOwnershipObservation(Duplicate, string.Empty, 1)]));
        var repairer = new Mock<IConfigRepairer>(MockBehavior.Strict);
        var port = new Mock<IShapeWritePort>(MockBehavior.Strict);
        var messages = new List<string>();

        RepairConfigCommand.Run(
            checker.Object,
            repairer.Object,
            _ => true,
            messages.Add,
            shapeWriter: port.Object,
            currentScenePrimitiveIds: () => Scene());

        Assert.Contains("1 refused", Assert.Single(messages), StringComparison.Ordinal);
        repairer.Verify(r => r.Repair(It.IsAny<ConfigIntegrityPlan>(), It.IsAny<bool>()), Times.Never);
        port.Verify(
            p => p.DeleteDuplicateOwnedShape(
                It.IsAny<int>(),
                It.IsAny<int>(),
                It.IsAny<string>(),
                It.IsAny<string>()),
            Times.Never);
    }

    [Fact]
    public void The_summary_names_removed_duplicates_and_claims_no_orphans()
    {
        var checker = new Mock<IConfigIntegrityChecker>();
        _ = checker.Setup(c => c.Check()).Returns(DuplicateOnly());
        var port = new Mock<IShapeWritePort>();
        _ = port.Setup(p => p.DeleteDuplicateOwnedShape(2, 1, Survivor, _survivorTag))
            .Returns(ShapeWriteOutcome.Ok());
        var messages = new List<string>();

        RepairConfigCommand.Run(
            checker.Object,
            NoOpRepairer().Object,
            _ => true,
            messages.Add,
            shapeWriter: port.Object,
            currentScenePrimitiveIds: () => Scene(Survivor));

        string summary = Assert.Single(messages);
        Assert.Contains("1 duplicate chart shape(s) removed.", summary, StringComparison.Ordinal);
        Assert.DoesNotContain("orphan", summary, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public void A_duplicate_delete_refusal_is_traced_and_the_summary_says_so()
    {
        var checker = new Mock<IConfigIntegrityChecker>();
        _ = checker.Setup(c => c.Check()).Returns(DuplicateOnly());
        var port = new Mock<IShapeWritePort>();
        _ = port.Setup(p => p.DeleteDuplicateOwnedShape(2, 1, Survivor, _survivorTag))
            .Returns(ShapeWriteOutcome.Refused(ShapeWriteRefusal.HostRejected));
        var messages = new List<string>();
        var records = new List<string>();

        RepairConfigCommand.Run(
            checker.Object,
            NoOpRepairer().Object,
            _ => true,
            messages.Add,
            trace: records.Add,
            shapeWriter: port.Object,
            currentScenePrimitiveIds: () => Scene(Survivor));

        Assert.Contains(
            records,
            record => string.Equals(
                record,
                $"gantt.repair shape refused={Duplicate} reason=HostRejected",
                StringComparison.Ordinal));
        Assert.DoesNotContain(
            "duplicate chart shape(s) removed",
            Assert.Single(messages),
            StringComparison.Ordinal);
    }

    [Fact]
    public void A_delete_refusal_does_not_stop_the_next_name()
    {
        const string SecondDuplicate = "1:Bar (3)";
        var checker = new Mock<IConfigIntegrityChecker>();
        _ = checker.Setup(c => c.Check()).Returns(
            Check(
                [DamagedFinding(Duplicate), DamagedFinding(SecondDuplicate)],
                [Surviving(), Copied(), new ShapeOwnershipObservation(SecondDuplicate, _survivorTag, 3)]));
        var port = new Mock<IShapeWritePort>();
        _ = port.Setup(p => p.DeleteDuplicateOwnedShape(2, 1, Survivor, _survivorTag))
            .Returns(ShapeWriteOutcome.Refused(ShapeWriteRefusal.HostRejected));
        _ = port.Setup(p => p.DeleteDuplicateOwnedShape(3, 1, Survivor, _survivorTag))
            .Returns(ShapeWriteOutcome.Ok());
        var messages = new List<string>();

        RepairConfigCommand.Run(
            checker.Object,
            NoOpRepairer().Object,
            _ => true,
            messages.Add,
            shapeWriter: port.Object,
            currentScenePrimitiveIds: () => Scene(Survivor));

        port.Verify(p => p.DeleteDuplicateOwnedShape(2, 1, Survivor, _survivorTag), Times.Once);
        port.Verify(
            p => p.DeleteDuplicateOwnedShape(3, 1, Survivor, _survivorTag),
            Times.Once);
        Assert.Contains(
            "1 duplicate chart shape(s) removed.",
            Assert.Single(messages),
            StringComparison.Ordinal);
    }

    [Fact]
    public void A_duplicate_with_a_null_port_throws_before_any_mutation()
    {
        var checker = new Mock<IConfigIntegrityChecker>();
        _ = checker.Setup(c => c.Check()).Returns(DuplicateOnly());
        var repairer = new Mock<IConfigRepairer>(MockBehavior.Strict);

        _ = Assert.Throws<ArgumentNullException>(() =>
            RepairConfigCommand.Run(
                checker.Object,
                repairer.Object,
                _ => true,
                _ => { },
                shapeWriter: null,
                currentScenePrimitiveIds: () => Scene(Survivor)));

        repairer.Verify(r => r.Repair(It.IsAny<ConfigIntegrityPlan>(), It.IsAny<bool>()), Times.Never);
    }

    [Fact]
    public void The_deferred_proof_remedy_is_presented_when_no_render_is_current()
    {
        var checker = new Mock<IConfigIntegrityChecker>();
        _ = checker.Setup(c => c.Check()).Returns(DuplicateOnly());
        var repairer = new Mock<IConfigRepairer>(MockBehavior.Strict);
        var messages = new List<string>();

        RepairConfigCommand.Run(
            checker.Object,
            repairer.Object,
            _ => true,
            messages.Add,
            currentScenePrimitiveIds: () => null);

        string summary = Assert.Single(messages);
        Assert.Contains(RepairConfigCommand.DeferredDuplicateRemedy, summary, StringComparison.Ordinal);
        repairer.Verify(r => r.Repair(It.IsAny<ConfigIntegrityPlan>(), It.IsAny<bool>()), Times.Never);
    }

    [Fact]
    public void A_second_run_after_repair_performs_zero_delete_calls()
    {
        var checker = new Mock<IConfigIntegrityChecker>();
        _ = checker.SetupSequence(c => c.Check())
            .Returns(DuplicateOnly())
            .Returns(Check());
        var port = new Mock<IShapeWritePort>();
        _ = port.Setup(p => p.DeleteDuplicateOwnedShape(2, 1, Survivor, _survivorTag))
            .Returns(ShapeWriteOutcome.Ok());
        var messages = new List<string>();

        RepairConfigCommand.Run(
            checker.Object,
            NoOpRepairer().Object,
            _ => true,
            messages.Add,
            shapeWriter: port.Object,
            currentScenePrimitiveIds: () => Scene(Survivor));
        RepairConfigCommand.Run(
            checker.Object,
            NoOpRepairer().Object,
            _ => true,
            messages.Add,
            shapeWriter: port.Object,
            currentScenePrimitiveIds: () => Scene(Survivor));

        port.Verify(p => p.DeleteDuplicateOwnedShape(2, 1, Survivor, _survivorTag), Times.Once);
        Assert.Equal(RepairConfigCommand.NothingToRepairMessage, messages[^1]);
    }

    [Fact]
    public void Classify_is_called_with_the_prefix_tag_factory_and_public_owned_name_predicate()
    {
        string source = File.ReadAllText(Path.Combine(
            RepositoryRoot(), "src", "GanttCreator.AddIn", "RepairConfigCommand.cs"));

        Assert.Contains("ShapeOwnershipTag.Prefix", source, StringComparison.Ordinal);
        Assert.Contains("ShapeOwnershipTag.ForPrimitiveId", source, StringComparison.Ordinal);
        Assert.Contains("GanttChartContract.CouldBeOwnedPrimitiveName", source, StringComparison.Ordinal);
    }

    private static string RepositoryRoot()
    {
        var directory = new DirectoryInfo(AppContext.BaseDirectory);
        while (directory is not null)
        {
            if (Directory.Exists(Path.Combine(directory.FullName, "src"))
                && File.Exists(Path.Combine(directory.FullName, "GanttCreator.slnx")))
            {
                return directory.FullName;
            }

            directory = directory.Parent;
        }

        throw new DirectoryNotFoundException("Could not locate the repository root.");
    }
}
