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

    private static ConfigIntegrityFinding DamagedFinding(string name, int collectionIndex) =>
        new(
            ConfigIntegrityFindingKind.OwnedShapeWithoutValidTag,
            "damaged",
            ShapeName: name,
            ShapeCollectionIndex: collectionIndex);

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
        Check([DamagedFinding(Duplicate, 2)], [Surviving(), Copied()]);

    [Fact]
    public void A_refused_configuration_plan_stops_before_any_shape_call()
    {
        var checker = new Mock<IConfigIntegrityChecker>();
        _ = checker.Setup(c => c.Check()).Returns(
            Check(
                [
                    DamagedFinding(Duplicate, 2),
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
            Check([DamagedFinding(Duplicate, 1)], [new ShapeOwnershipObservation(Duplicate, string.Empty, 1)]));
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
                [DamagedFinding(Duplicate, 2), DamagedFinding(SecondDuplicate, 3)],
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
    public void A_same_name_damaged_shape_keeps_its_refuse_finding_and_blocks_all_mutation()
    {
        // Survivor X at 1, proven copy X at 2 (same name, survivor tag), damaged X at 3
        // (blank text). Only index 2 may be excluded; index 3 keeps its Refuse finding, so
        // the plan refuses and neither the repairer nor the shape port is ever called.
        var checker = new Mock<IConfigIntegrityChecker>();
        _ = checker.Setup(c => c.Check()).Returns(
            Check(
                [DamagedFinding(Survivor, 2), DamagedFinding(Survivor, 3)],
                [
                    Surviving(),
                    new ShapeOwnershipObservation(Survivor, _survivorTag, 2),
                    new ShapeOwnershipObservation(Survivor, string.Empty, 3),
                ]));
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
    public void Two_proven_duplicates_of_one_survivor_are_deleted_in_descending_index_order()
    {
        const string SecondDuplicate = "1:Bar (3)";
        var checker = new Mock<IConfigIntegrityChecker>();
        _ = checker.Setup(c => c.Check()).Returns(
            Check(
                [DamagedFinding(Duplicate, 2), DamagedFinding(SecondDuplicate, 3)],
                [Surviving(), Copied(), new ShapeOwnershipObservation(SecondDuplicate, _survivorTag, 3)]));
        var port = new Mock<IShapeWritePort>();
        var deletedIndexes = new List<int>();
        _ = port.Setup(p => p.DeleteDuplicateOwnedShape(
                It.IsAny<int>(),
                It.IsAny<int>(),
                It.IsAny<string>(),
                It.IsAny<string>()))
            .Callback<int, int, string, string>((index, _, _, _) => deletedIndexes.Add(index))
            .Returns(ShapeWriteOutcome.Ok());
        var messages = new List<string>();

        RepairConfigCommand.Run(
            checker.Object,
            NoOpRepairer().Object,
            _ => true,
            messages.Add,
            shapeWriter: port.Object,
            currentScenePrimitiveIds: () => Scene(Survivor));

        // Descending: deleting index 3 first never shifts the pending index-2 target.
        Assert.Equal([3, 2], deletedIndexes);
        Assert.Contains(
            "2 duplicate chart shape(s) removed.",
            Assert.Single(messages),
            StringComparison.Ordinal);
    }

    [Fact]
    public void An_exact_copy_with_no_scene_and_no_findings_still_carries_the_remedy()
    {
        var checker = new Mock<IConfigIntegrityChecker>();
        _ = checker.Setup(c => c.Check()).Returns(
            Check([], [Surviving(), new ShapeOwnershipObservation(Survivor, _survivorTag, 2)]));
        var repairer = new Mock<IConfigRepairer>(MockBehavior.Strict);
        var port = new Mock<IShapeWritePort>(MockBehavior.Strict);
        var messages = new List<string>();

        RepairConfigCommand.Run(
            checker.Object,
            repairer.Object,
            _ => true,
            messages.Add,
            shapeWriter: port.Object,
            currentScenePrimitiveIds: () => null);

        string summary = Assert.Single(messages);
        Assert.Contains(RepairConfigCommand.DeferredDuplicateRemedy, summary, StringComparison.Ordinal);
        Assert.DoesNotContain("needed no repair", summary, StringComparison.Ordinal);
        port.Verify(
            p => p.DeleteDuplicateOwnedShape(
                It.IsAny<int>(), It.IsAny<int>(), It.IsAny<string>(), It.IsAny<string>()),
            Times.Never);
    }

    [Fact]
    public void An_exact_copy_whose_tag_is_absent_from_the_scene_carries_the_remedy()
    {
        var checker = new Mock<IConfigIntegrityChecker>();
        _ = checker.Setup(c => c.Check()).Returns(
            Check([], [Surviving(), new ShapeOwnershipObservation(Survivor, _survivorTag, 2)]));
        var messages = new List<string>();

        RepairConfigCommand.Run(
            checker.Object,
            NoOpRepairer().Object,
            _ => true,
            messages.Add,
            currentScenePrimitiveIds: () => Scene("1:Other"));

        Assert.Contains(
            RepairConfigCommand.DeferredDuplicateRemedy,
            Assert.Single(messages),
            StringComparison.Ordinal);
    }

    [Fact]
    public void A_declined_confirmation_reports_the_duplicates_not_removed()
    {
        var checker = new Mock<IConfigIntegrityChecker>();
        _ = checker.Setup(c => c.Check()).Returns(DuplicateOnly());
        var messages = new List<string>();

        RepairConfigCommand.Run(
            checker.Object,
            NoOpRepairer(expectedConfirmation: false).Object,
            _ => false,
            messages.Add,
            shapeWriter: new Mock<IShapeWritePort>(MockBehavior.Strict).Object,
            currentScenePrimitiveIds: () => Scene(Survivor));

        Assert.Contains(
            "1 duplicate chart shape(s) were not removed because the repair was declined.",
            Assert.Single(messages),
            StringComparison.Ordinal);
    }

    [Fact]
    public void Refused_and_removed_duplicate_counts_reach_the_summary_and_trace()
    {
        const string SecondDuplicate = "1:Bar (3)";
        var checker = new Mock<IConfigIntegrityChecker>();
        _ = checker.Setup(c => c.Check()).Returns(
            Check(
                [DamagedFinding(Duplicate, 2), DamagedFinding(SecondDuplicate, 3)],
                [Surviving(), Copied(), new ShapeOwnershipObservation(SecondDuplicate, _survivorTag, 3)]));
        var port = new Mock<IShapeWritePort>();
        _ = port.Setup(p => p.DeleteDuplicateOwnedShape(3, 1, Survivor, _survivorTag))
            .Returns(ShapeWriteOutcome.Refused(ShapeWriteRefusal.HostRejected));
        _ = port.Setup(p => p.DeleteDuplicateOwnedShape(2, 1, Survivor, _survivorTag))
            .Returns(ShapeWriteOutcome.Ok());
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

        string summary = Assert.Single(messages);
        Assert.Contains("1 duplicate chart shape(s) removed.", summary, StringComparison.Ordinal);
        Assert.Contains(
            "1 duplicate chart shape(s) could not be removed.",
            summary,
            StringComparison.Ordinal);
        Assert.Contains(
            records,
            record => record.Contains("duplicates-removed=1", StringComparison.Ordinal)
                && record.Contains("duplicates-refused=1", StringComparison.Ordinal));
    }

    /// <summary>CR02 verification (already fixed by 4393ab46): a stateful fake whose
    /// collection genuinely shifts on delete proves the survivor and sentinels survive
    /// two consecutive index-shifting deletes. The live copy/paste case remains owed to
    /// verify-office.ps1.</summary>
    [Fact]
    public void Two_proven_duplicates_survive_a_genuinely_shifting_collection()
    {
        const string SecondDuplicate = "1:Bar (3)";
        var checker = new Mock<IConfigIntegrityChecker>();
        _ = checker.Setup(c => c.Check()).Returns(
            Check(
                [DamagedFinding(Duplicate, 2), DamagedFinding(SecondDuplicate, 3)],
                [Surviving(), Copied(), new ShapeOwnershipObservation(SecondDuplicate, _survivorTag, 3)]));
        var port = new Mock<IShapeWritePort>();
        // 1-based collection positions: survivor at 1, duplicates at 2 and 3, sentinel at 4.
        var collection = new List<int> { 1, 2, 3, 4 };
        var failures = new List<string>();
        _ = port.Setup(p => p.DeleteDuplicateOwnedShape(
                It.IsAny<int>(),
                It.IsAny<int>(),
                It.IsAny<string>(),
                It.IsAny<string>()))
            .Callback<int, int, string, string>((index, survivorIndex, _, _) =>
            {
                if (index < 1 || index > collection.Count)
                {
                    failures.Add($"index {index} out of range for count {collection.Count}");
                    return;
                }

                if (collection[index - 1] != index || collection[survivorIndex - 1] != survivorIndex)
                {
                    failures.Add($"positional proof broken at index {index}");
                    return;
                }

                collection.RemoveAt(index - 1);
            })
            .Returns(ShapeWriteOutcome.Ok());
        var messages = new List<string>();

        RepairConfigCommand.Run(
            checker.Object,
            NoOpRepairer().Object,
            _ => true,
            messages.Add,
            shapeWriter: port.Object,
            currentScenePrimitiveIds: () => Scene(Survivor));

        Assert.Empty(failures);
        Assert.Equal([1, 4], collection);
        Assert.Contains(
            "2 duplicate chart shape(s) removed.",
            Assert.Single(messages),
            StringComparison.Ordinal);
    }

    /// <summary>CR09 (R9.4 Option A carve-out): structural recovery commits under its own
    /// confirmation, then a later Refuse finding stops every plan mutation — no config
    /// repair, no duplicate delete — and the terminal wording names both facts.</summary>
    [Fact]
    public void Recovery_then_a_refusal_commits_recovery_and_mutates_no_plan()
    {
        var checker = new Mock<IConfigIntegrityChecker>();
        _ = checker.Setup(c => c.Check()).Returns(
            Check(
                [
                    DamagedFinding(Duplicate, 2),
                    new ConfigIntegrityFinding(ConfigIntegrityFindingKind.SecondHelperSheet, "extra"),
                ],
                [Surviving(), Copied()]));
        var repairer = new Mock<IConfigRepairer>(MockBehavior.Strict);
        var port = new Mock<IShapeWritePort>(MockBehavior.Strict);
        var recovery = new Mock<IWorkbookRecovery>();
        var inspection = new WorkbookRecoveryInspection(
            TableReadable: false,
            TablePresent: false,
            ConfigurationPresent: true,
            NeedsRecovery: true,
            TargetSheetName: "Gantt Data",
            BodyRowCount: 2,
            HeaderPlan: null,
            StructurePlan: null,
            RequiresConfirmation: true,
            ConfirmationMessage: "Adopt 2 rows?",
            Refusal: null);
        _ = recovery.Setup(r => r.Inspect()).Returns(inspection);
        _ = recovery.Setup(r => r.Recover(inspection, true))
            .Returns(new WorkbookRecoveryOutcome(true, true, false, 2, null));
        var messages = new List<string>();
        int refreshes = 0;

        RepairConfigCommand.Run(
            checker.Object,
            repairer.Object,
            _ => true,
            messages.Add,
            recovery: recovery.Object,
            onChanged: () => refreshes++,
            shapeWriter: port.Object,
            currentScenePrimitiveIds: () => Scene(Survivor));

        // The carve-out: recovery committed before the check.
        recovery.Verify(r => r.Recover(inspection, true), Times.Once);
        // Zero plan mutations after the refusal.
        repairer.Verify(r => r.Repair(It.IsAny<ConfigIntegrityPlan>(), It.IsAny<bool>()), Times.Never);
        port.Verify(
            p => p.DeleteDuplicateOwnedShape(
                It.IsAny<int>(), It.IsAny<int>(), It.IsAny<string>(), It.IsAny<string>()),
            Times.Never);

        string summary = Assert.Single(messages);
        Assert.Contains("Rebuilt tblGanttData", summary, StringComparison.Ordinal);
        Assert.Contains("1 refused", summary, StringComparison.Ordinal);
        Assert.DoesNotContain("needed no repair", summary, StringComparison.Ordinal);
        Assert.Equal(1, refreshes);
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
