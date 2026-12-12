using GanttCreator.Core;
using GanttCreator.Core.ConfigIntegrity;
using GanttCreator.Office;
using Moq;

namespace GanttCreator.AddIn.Tests;

// Shares the diagnostics-service collection: this class drives product callbacks that
// resolve the process-wide CommandBoundary/DiagnosticsService singletons at call time, so
// running it beside the host-lifecycle tests injects technical records into their logs.
[Collection("diagnostics-service")]
public sealed class RepairConfigCommandTests
{
    private static ConfigIntegrityCheckOutcome Check(params ConfigIntegrityFinding[] findings) =>
        ConfigIntegrityCheckOutcome.Ok(findings);

    [Fact]
    public void Run_reports_nothing_to_repair_for_a_valid_workbook()
    {
        var checker = new Mock<IConfigIntegrityChecker>();
        _ = checker.Setup(c => c.Check()).Returns(Check());
        var repairer = new Mock<IConfigRepairer>(MockBehavior.Strict);
        var messages = new List<string>();

        RepairConfigCommand.Run(checker.Object, repairer.Object, _ => true, messages.Add);

        Assert.Equal(RepairConfigCommand.NothingToRepairMessage, Assert.Single(messages));
        repairer.Verify(r => r.Repair(It.IsAny<ConfigIntegrityPlan>(), It.IsAny<bool>()), Times.Never);
    }

    [Fact]
    public void Run_rebuilds_the_table_before_the_configuration_check_and_schedules_one_refresh()
    {
        var checker = new Mock<IConfigIntegrityChecker>();
        _ = checker.Setup(c => c.Check()).Returns(Check());
        var repairer = new Mock<IConfigRepairer>(MockBehavior.Strict);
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
        var refreshes = 0;

        RepairConfigCommand.Run(
            checker.Object,
            repairer.Object,
            _ => true,
            messages.Add,
            recovery.Object,
            () => refreshes++);

        recovery.Verify(r => r.Recover(inspection, true), Times.Once);
        checker.Verify(c => c.Check(), Times.Once);
        Assert.Contains("Rebuilt tblGanttData", Assert.Single(messages), StringComparison.Ordinal);
        Assert.Contains("adopted 2 row", messages[0], StringComparison.Ordinal);
        Assert.Equal(1, refreshes);
    }

    [Fact]
    public void Run_declines_the_rebuild_confirmation_and_mutates_nothing()
    {
        var checker = new Mock<IConfigIntegrityChecker>(MockBehavior.Strict);
        var repairer = new Mock<IConfigRepairer>(MockBehavior.Strict);
        var recovery = new Mock<IWorkbookRecovery>();
        var inspection = new WorkbookRecoveryInspection(
            TableReadable: false,
            TablePresent: false,
            ConfigurationPresent: true,
            NeedsRecovery: true,
            TargetSheetName: "Gantt Data",
            BodyRowCount: 1,
            HeaderPlan: null,
            StructurePlan: null,
            RequiresConfirmation: true,
            ConfirmationMessage: "Adopt 1 row?",
            Refusal: null);
        _ = recovery.Setup(r => r.Inspect()).Returns(inspection);
        var messages = new List<string>();

        RepairConfigCommand.Run(
            checker.Object,
            repairer.Object,
            _ => false,
            messages.Add,
            recovery.Object);

        recovery.Verify(r => r.Recover(It.IsAny<WorkbookRecoveryInspection>(), It.IsAny<bool>()), Times.Never);
        checker.Verify(c => c.Check(), Times.Never);
        Assert.Equal(RepairConfigCommand.CancelledMessage, Assert.Single(messages));
    }

    [Fact]
    public void Run_schedules_a_refresh_after_a_configuration_repair()
    {
        var checker = new Mock<IConfigIntegrityChecker>();
        _ = checker.Setup(c => c.Check()).Returns(Check(
            new ConfigIntegrityFinding(ConfigIntegrityFindingKind.IdentityDamage, "identity")));
        var repairer = new Mock<IConfigRepairer>();
        _ = repairer.Setup(r => r.Repair(It.IsAny<ConfigIntegrityPlan>(), true))
            .Returns(ConfigRepairOutcome.Ok(1, 0, 0));
        var messages = new List<string>();
        var refreshes = 0;

        RepairConfigCommand.Run(
            checker.Object,
            repairer.Object,
            _ => true,
            messages.Add,
            onChanged: () => refreshes++);

        Assert.Equal(1, refreshes);
        Assert.Contains("1 repaired", Assert.Single(messages), StringComparison.Ordinal);
    }

    [Fact]
    public void Run_declines_confirmation_and_stops_before_repair()
    {
        var checker = new Mock<IConfigIntegrityChecker>();
        _ = checker.Setup(c => c.Check()).Returns(Check(
            new ConfigIntegrityFinding(ConfigIntegrityFindingKind.IdentityDamage, "identity")));
        var repairer = new Mock<IConfigRepairer>();
        _ = repairer.Setup(r => r.Repair(It.IsAny<ConfigIntegrityPlan>(), false))
            .Returns(ConfigRepairOutcome.Ok(0, 1, 0));
        var confirmations = new List<string>();
        var messages = new List<string>();

        RepairConfigCommand.Run(
            checker.Object,
            repairer.Object,
            message => { confirmations.Add(message); return false; },
            messages.Add);

        Assert.Single(confirmations);
        Assert.Contains("1", confirmations[0], StringComparison.Ordinal);
        repairer.Verify(r => r.Repair(It.IsAny<ConfigIntegrityPlan>(), false), Times.Once);
        Assert.Contains("0 repaired", Assert.Single(messages), StringComparison.Ordinal);
    }

    [Fact]
    public void Run_confirms_and_repairs_confirm_required_findings()
    {
        var checker = new Mock<IConfigIntegrityChecker>();
        _ = checker.Setup(c => c.Check()).Returns(Check(
            new ConfigIntegrityFinding(ConfigIntegrityFindingKind.IdentityDamage, "identity")));
        var repairer = new Mock<IConfigRepairer>();
        _ = repairer.Setup(r => r.Repair(It.IsAny<ConfigIntegrityPlan>(), true))
            .Returns(ConfigRepairOutcome.Ok(1, 0, 0));
        var messages = new List<string>();

        RepairConfigCommand.Run(checker.Object, repairer.Object, _ => true, messages.Add);

        repairer.Verify(r => r.Repair(It.IsAny<ConfigIntegrityPlan>(), true), Times.Once);
        Assert.Contains("1 repaired", Assert.Single(messages), StringComparison.Ordinal);
    }

    [Fact]
    public void Run_refuses_before_repair_when_a_plan_contains_an_unsafe_finding()
    {
        var checker = new Mock<IConfigIntegrityChecker>();
        _ = checker.Setup(c => c.Check()).Returns(Check(
            new ConfigIntegrityFinding(ConfigIntegrityFindingKind.SecondHelperSheet, "extra")));
        var repairer = new Mock<IConfigRepairer>(MockBehavior.Strict);
        var messages = new List<string>();

        RepairConfigCommand.Run(checker.Object, repairer.Object, _ => true, messages.Add);

        repairer.Verify(r => r.Repair(It.IsAny<ConfigIntegrityPlan>(), It.IsAny<bool>()), Times.Never);
        Assert.Contains("1 refused", Assert.Single(messages), StringComparison.Ordinal);
    }

    [Fact]
    public void Run_surfaces_a_no_workbook_check_refusal()
    {
        var checker = new Mock<IConfigIntegrityChecker>();
        _ = checker.Setup(c => c.Check()).Returns(ConfigIntegrityCheckOutcome.NoActiveWorkbook());
        var repairer = new Mock<IConfigRepairer>(MockBehavior.Strict);
        var messages = new List<string>();

        RepairConfigCommand.Run(checker.Object, repairer.Object, _ => true, messages.Add);

        Assert.Contains("open workbook", Assert.Single(messages), StringComparison.OrdinalIgnoreCase);
        repairer.Verify(r => r.Repair(It.IsAny<ConfigIntegrityPlan>(), It.IsAny<bool>()), Times.Never);
    }

    /// <summary>
    /// The repairer must reuse the host's catalogue writer, because that instance carries the
    /// rolling log. The adapter's default writer has no sink, so a host-rejected write discards
    /// its exception, HRESULT and table progress with the typed refusal (live 2026-11-24, where
    /// the first Fix failed with no record at all).
    /// </summary>
    [Fact]
    public void RunForExcel_reuses_the_logged_host_catalogue_writer()
    {
        string source = File.ReadAllText(Path.Combine(
            RepositoryRoot(), "src", "GanttCreator.AddIn", "RepairConfigCommand.cs"));

        Assert.Contains(
            "catalogueWriter: RibbonStateService.Instance.GetCatalogueWriter()",
            source,
            StringComparison.Ordinal);
    }

    [Fact]
    public void Run_traces_the_repair_outcome()
    {
        var checker = new Mock<IConfigIntegrityChecker>();
        _ = checker.Setup(c => c.Check()).Returns(Check(
            new ConfigIntegrityFinding(ConfigIntegrityFindingKind.IdentityDamage, "identity")));
        var repairer = new Mock<IConfigRepairer>();
        _ = repairer.Setup(r => r.Repair(It.IsAny<ConfigIntegrityPlan>(), true))
            .Returns(ConfigRepairOutcome.Ok(1, 0, 0));
        var records = new List<string>();

        RepairConfigCommand.Run(
            checker.Object,
            repairer.Object,
            _ => true,
            _ => { },
            trace: records.Add);

        Assert.Contains(
            records,
            record => string.Equals(
                record,
                "gantt.repair outcome repaired=1 confirm-skipped=0 refused=0 quarantined=0 duplicates-removed=0 duplicates-refused=0",
                StringComparison.Ordinal));
    }

    [Fact]
    public void Run_traces_a_repairer_refusal()
    {
        var checker = new Mock<IConfigIntegrityChecker>();
        _ = checker.Setup(c => c.Check()).Returns(Check(
            new ConfigIntegrityFinding(ConfigIntegrityFindingKind.IdentityDamage, "identity")));
        var repairer = new Mock<IConfigRepairer>();
        _ = repairer.Setup(r => r.Repair(It.IsAny<ConfigIntegrityPlan>(), true))
            .Returns(ConfigRepairOutcome.Refused(ConfigRepairRefusalReason.CatalogueWriteRefused));
        var records = new List<string>();
        var messages = new List<string>();

        RepairConfigCommand.Run(
            checker.Object,
            repairer.Object,
            _ => true,
            messages.Add,
            trace: records.Add);

        Assert.Contains(
            records,
            record => string.Equals(record, "gantt.repair refused=CatalogueWriteRefused", StringComparison.Ordinal));
        Assert.Contains("safely write", Assert.Single(messages), StringComparison.OrdinalIgnoreCase);
    }

    /// <summary>
    /// The whole sequence runs inside one protection window, which closes once - including on
    /// the "nothing to repair" path, which returns before any write.
    /// </summary>
    /// <remarks>
    /// Owner report 2026-11-27: a workbook with locked cells and hidden columns needed Fix two or
    /// three times, because each stage refuses a protected target rather than writing through it.
    /// The open-before-check and close-last order is the whole fix, so it is pinned rather than
    /// inferred from the adapters.
    /// </remarks>
    [Fact]
    public void Run_holds_the_protection_window_for_the_whole_sequence()
    {
        List<string> order = [];
        var checker = new Mock<IConfigIntegrityChecker>();
        _ = checker.Setup(c => c.Check()).Returns(() =>
        {
            order.Add("check");
            return Check();
        });
        var repairer = new Mock<IConfigRepairer>(MockBehavior.Strict);

        RepairConfigCommand.Run(
            checker.Object,
            repairer.Object,
            _ => true,
            _ => order.Add("present"),
            openProtectionScope: () =>
            {
                order.Add("open");
                return new FlagScope(() => order.Add("close"));
            });

        Assert.Equal(["open", "check", "present", "close"], order);
        repairer.Verify(r => r.Repair(It.IsAny<ConfigIntegrityPlan>(), It.IsAny<bool>()), Times.Never);
    }

    /// <summary>
    /// A repairer refusal still restores protection, so a failed Fix cannot leave the workbook
    /// unlocked.
    /// </summary>
    [Fact]
    public void Run_restores_protection_when_the_repairer_refuses()
    {
        var checker = new Mock<IConfigIntegrityChecker>();
        _ = checker.Setup(c => c.Check()).Returns(Check(
            new ConfigIntegrityFinding(ConfigIntegrityFindingKind.IdentityDamage, "identity")));
        var repairer = new Mock<IConfigRepairer>();
        _ = repairer.Setup(r => r.Repair(It.IsAny<ConfigIntegrityPlan>(), true))
            .Returns(ConfigRepairOutcome.Refused(ConfigRepairRefusalReason.CatalogueWriteRefused));
        int closes = 0;
        var messages = new List<string>();

        RepairConfigCommand.Run(
            checker.Object,
            repairer.Object,
            _ => true,
            messages.Add,
            openProtectionScope: () => new FlagScope(() => closes++));

        Assert.Equal(1, closes);
        Assert.Single(messages);
    }

    /// <summary>
    /// One activation repairs while the window is open, and the refresh that follows sees a
    /// restored workbook.
    /// </summary>
    [Fact]
    public void Run_repairs_in_one_pass_while_the_protection_window_is_open()
    {
        bool released = false;
        int repairCalls = 0;
        var checker = new Mock<IConfigIntegrityChecker>();
        _ = checker.Setup(c => c.Check()).Returns(Check(
            new ConfigIntegrityFinding(ConfigIntegrityFindingKind.IdentityDamage, "identity")));
        var repairer = new Mock<IConfigRepairer>();
        _ = repairer.Setup(r => r.Repair(It.IsAny<ConfigIntegrityPlan>(), true)).Returns(() =>
        {
            Assert.True(released, "the repair must run with the protection window open");
            repairCalls++;
            return ConfigRepairOutcome.Ok(1, 0, 0);
        });
        int refreshes = 0;

        RepairConfigCommand.Run(
            checker.Object,
            repairer.Object,
            _ => true,
            _ => { },
            onChanged: () => refreshes++,
            openProtectionScope: () =>
            {
                released = true;
                return new FlagScope(() => released = false);
            });

        Assert.Equal(1, repairCalls);
        Assert.Equal(1, refreshes);
        Assert.False(released);
    }

    /// <summary>
    /// R9.3: a healthy workbook schedules no refresh, so Fix cannot rebuild a chart the
    /// user did not change.
    /// </summary>
    [Fact]
    public void The_command_schedules_no_refresh_when_nothing_changed()
    {
        var checker = new Mock<IConfigIntegrityChecker>();
        _ = checker.Setup(c => c.Check()).Returns(Check());
        var repairer = new Mock<IConfigRepairer>(MockBehavior.Strict);
        int refreshes = 0;

        RepairConfigCommand.Run(
            checker.Object,
            repairer.Object,
            _ => true,
            _ => { },
            onChanged: () => refreshes++);

        Assert.Equal(0, refreshes);
        repairer.Verify(r => r.Repair(It.IsAny<ConfigIntegrityPlan>(), It.IsAny<bool>()), Times.Never);
    }

    /// <summary>
    /// R9.3: one repair schedules exactly one coalesced refresh, never one per finding.
    /// </summary>
    [Fact]
    public void The_command_schedules_exactly_one_refresh_after_a_change()
    {
        var checker = new Mock<IConfigIntegrityChecker>();
        _ = checker.Setup(c => c.Check()).Returns(Check(
            new ConfigIntegrityFinding(ConfigIntegrityFindingKind.IdentityDamage, "identity")));
        var repairer = new Mock<IConfigRepairer>();
        _ = repairer.Setup(r => r.Repair(It.IsAny<ConfigIntegrityPlan>(), true))
            .Returns(ConfigRepairOutcome.Ok(1, 0, 0));
        int refreshes = 0;

        RepairConfigCommand.Run(
            checker.Object,
            repairer.Object,
            _ => true,
            _ => { },
            onChanged: () => refreshes++);

        Assert.Equal(1, refreshes);
    }

    /// <summary>
    /// R9.3 refused-fixture control: a newer schema stops before the repairer and
    /// schedules no refresh, so the snapshot cannot change.
    /// </summary>
    [Fact]
    public void A_refused_fixture_performs_zero_repairer_calls_and_schedules_no_refresh()
    {
        var checker = new Mock<IConfigIntegrityChecker>();
        _ = checker.Setup(c => c.Check()).Returns(Check(
            new ConfigIntegrityFinding(ConfigIntegrityFindingKind.SchemaVersionNewer, "version 99")));
        var repairer = new Mock<IConfigRepairer>(MockBehavior.Strict);
        var messages = new List<string>();
        int refreshes = 0;

        RepairConfigCommand.Run(
            checker.Object,
            repairer.Object,
            _ => true,
            messages.Add,
            onChanged: () => refreshes++);

        repairer.Verify(r => r.Repair(It.IsAny<ConfigIntegrityPlan>(), It.IsAny<bool>()), Times.Never);
        Assert.Equal(0, refreshes);
        Assert.Contains("1 refused", Assert.Single(messages), StringComparison.Ordinal);
    }

    /// <summary>
    /// R9.3 declined-confirmation control: the repairer is told the confirmation was
    /// declined, repairs nothing, and no refresh is scheduled. Declining means "do not
    /// touch my user rows", not "abandon the auto-repairable findings", which is why the
    /// call still happens with <c>confirmed: false</c>.
    /// </summary>
    [Fact]
    public void A_declined_confirmation_calls_the_repairer_unconfirmed_and_schedules_no_refresh()
    {
        var checker = new Mock<IConfigIntegrityChecker>();
        _ = checker.Setup(c => c.Check()).Returns(Check(
            new ConfigIntegrityFinding(ConfigIntegrityFindingKind.IdentityDamage, "identity")));
        var repairer = new Mock<IConfigRepairer>();
        _ = repairer.Setup(r => r.Repair(It.IsAny<ConfigIntegrityPlan>(), false))
            .Returns(ConfigRepairOutcome.Ok(0, 1, 0));
        var messages = new List<string>();
        int refreshes = 0;

        RepairConfigCommand.Run(
            checker.Object,
            repairer.Object,
            _ => false,
            messages.Add,
            onChanged: () => refreshes++);

        repairer.Verify(r => r.Repair(It.IsAny<ConfigIntegrityPlan>(), false), Times.Once);
        Assert.Equal(0, refreshes);
        Assert.Contains("0 repaired", Assert.Single(messages), StringComparison.Ordinal);
        Assert.Contains("1 skipped", messages[0], StringComparison.Ordinal);
    }

    /// <summary>
    /// R9.3 failed-recovery control: a refused inspection presents the typed sentence
    /// and never reaches the checker, the repairer, or the refresh scheduler.
    /// </summary>
    [Fact]
    public void A_failed_recovery_reports_its_typed_refusal_and_changes_nothing()
    {
        var checker = new Mock<IConfigIntegrityChecker>(MockBehavior.Strict);
        var repairer = new Mock<IConfigRepairer>(MockBehavior.Strict);
        var recovery = new Mock<IWorkbookRecovery>();
        var inspection = new WorkbookRecoveryInspection(
            TableReadable: false,
            TablePresent: false,
            ConfigurationPresent: false,
            NeedsRecovery: false,
            TargetSheetName: null,
            BodyRowCount: 0,
            HeaderPlan: null,
            StructurePlan: null,
            RequiresConfirmation: false,
            ConfirmationMessage: null,
            Refusal: WorkbookRecoveryRefusalReason.TargetProtected);
        _ = recovery.Setup(r => r.Inspect()).Returns(inspection);
        var messages = new List<string>();
        int refreshes = 0;

        RepairConfigCommand.Run(
            checker.Object,
            repairer.Object,
            _ => true,
            messages.Add,
            recovery.Object,
            () => refreshes++);

        recovery.Verify(r => r.Recover(It.IsAny<WorkbookRecoveryInspection>(), It.IsAny<bool>()), Times.Never);
        checker.Verify(c => c.Check(), Times.Never);
        repairer.Verify(r => r.Repair(It.IsAny<ConfigIntegrityPlan>(), It.IsAny<bool>()), Times.Never);
        Assert.Equal(0, refreshes);
        Assert.Contains("protected", Assert.Single(messages), StringComparison.OrdinalIgnoreCase);
    }

    private sealed class FlagScope(Action onDispose) : IDisposable
    {
        public void Dispose() => onDispose();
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

    [Fact]
    public void Run_rejects_null_dependencies()
    {
        var checker = new Mock<IConfigIntegrityChecker>();
        var repairer = new Mock<IConfigRepairer>();
        Assert.Throws<ArgumentNullException>(() => RepairConfigCommand.Run(null!, repairer.Object, _ => true, _ => { }));
        Assert.Throws<ArgumentNullException>(() => RepairConfigCommand.Run(checker.Object, null!, _ => true, _ => { }));
        Assert.Throws<ArgumentNullException>(() => RepairConfigCommand.Run(checker.Object, repairer.Object, null!, _ => { }));
        Assert.Throws<ArgumentNullException>(() => RepairConfigCommand.Run(checker.Object, repairer.Object, _ => true, null!));
    }
}
