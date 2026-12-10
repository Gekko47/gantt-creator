using GanttCreator.Core;
using GanttCreator.Core.ConfigIntegrity;
using GanttCreator.Office;

namespace GanttCreator.Office.ContractTests;

/// <summary>
/// The R9.3 recovery fixture matrix at the pure seam: every fixture's damage maps to
/// one finding kind, one table attribution, and one classification, and the plan puts
/// it in exactly one repair partition.
/// </summary>
/// <remarks>
/// <para>
/// The command-level controls live in <c>GanttCreator.AddIn.Tests</c> because
/// <c>RepairConfigCommand</c> is internal to the AddIn project, and the Office
/// contract-test project must not gain an AddIn reference (that would invert the
/// project boundary the architecture tests pin). The partition assertions here are the
/// proof those controls rely on: a refused finding makes <c>RefusedFindings</c>
/// non-empty, which is the command's early-return condition before any repairer call.
/// </para>
/// <para>
/// <c>SecondHelperSheet</c> and <c>ConfigurationAmbiguous</c> are contract-only: live
/// Excel enforces workbook-unique sheet names, so those two states cannot be planted in
/// a host workbook. Their values are still part of the closed matrix and are pinned
/// here.
/// </para>
/// </remarks>
public sealed class CorruptedSettingsRecoveryContractTests
{
    /// <summary>
    /// One row per fixture in the R9.3 matrix. The table name is the attribution the
    /// reader must supply for a table-scoped fault; a workbook-level fault carries none.
    /// </summary>
    public static TheoryData<string, ConfigIntegrityFindingKind, string?, ConfigRepairClassification> Fixtures =>
        new()
        {
            { "MissingConfig", ConfigIntegrityFindingKind.ConfigSheetMissing, null, ConfigRepairClassification.Refuse },
            { "CatalogTableMissingMetrics", ConfigIntegrityFindingKind.CatalogueTableMissing, GanttCatalogues.MetricsTableName, ConfigRepairClassification.AutoRepair },
            { "CatalogTableMissingStyles", ConfigIntegrityFindingKind.CatalogueTableMissing, GanttCatalogues.StylesTableName, ConfigRepairClassification.ConfirmRequired },
            { "CatalogueHashMismatch", ConfigIntegrityFindingKind.CatalogueHashMismatch, null, ConfigRepairClassification.AutoRepair },
            { "CatalogueCorruptTypes", ConfigIntegrityFindingKind.CatalogueTableCorrupt, GanttCatalogues.TypesTableName, ConfigRepairClassification.AutoRepair },
            { "CatalogueCorruptStyles", ConfigIntegrityFindingKind.CatalogueTableCorrupt, GanttCatalogues.StylesTableName, ConfigRepairClassification.ConfirmRequired },
            { "CatalogueCorruptSettings", ConfigIntegrityFindingKind.CatalogueTableCorrupt, GanttCatalogues.SettingsTableName, ConfigRepairClassification.ConfirmRequired },
            { "SchemaOlderStructural", ConfigIntegrityFindingKind.SchemaVersionOlder, null, ConfigRepairClassification.ConfirmRequired },
            { "SchemaOlderAdditive", ConfigIntegrityFindingKind.SchemaVersionOlderAdditive, null, ConfigRepairClassification.AutoRepair },
            { "SchemaNewer", ConfigIntegrityFindingKind.SchemaVersionNewer, null, ConfigRepairClassification.Refuse },
            { "WrongVisibility", ConfigIntegrityFindingKind.WrongVisibility, null, ConfigRepairClassification.AutoRepair },
            { "SecondHelperSheet", ConfigIntegrityFindingKind.SecondHelperSheet, null, ConfigRepairClassification.Refuse },
            { "ScheduleDataOnConfig", ConfigIntegrityFindingKind.ScheduleDataOnConfig, null, ConfigRepairClassification.Refuse },
            { "DataTableUnexpectedSheet", ConfigIntegrityFindingKind.DataTableOnUnexpectedSheet, null, ConfigRepairClassification.Refuse },
        };

    [Theory]
    [MemberData(nameof(Fixtures))]
    public void The_fixture_is_detected_with_the_expected_finding_and_classification(
        string fixture,
        ConfigIntegrityFindingKind kind,
        string? tableName,
        ConfigRepairClassification expected)
    {
        ConfigIntegrityFinding finding = Finding(kind, tableName);

        Assert.Equal(expected, ConfigIntegrityPlan.Classify(finding));
        Assert.Equal(kind, finding.Kind);
        Assert.Equal(tableName, finding.TableName);
        Assert.False(string.IsNullOrWhiteSpace(fixture));
    }

    /// <summary>
    /// The command's three branches read exactly one partition each: refused findings
    /// stop before the repairer, auto findings repair without a confirmation, and
    /// confirm-required findings ask first.
    /// </summary>
    [Theory]
    [MemberData(nameof(Fixtures))]
    public void The_fixture_lands_in_exactly_one_plan_partition(
        string fixture,
        ConfigIntegrityFindingKind kind,
        string? tableName,
        ConfigRepairClassification expected)
    {
        ConfigIntegrityPlan plan = ConfigIntegrityPlan.Build([Finding(kind, tableName)]);

        ConfigIntegrityFinding planned = Assert.Single(plan.Findings);
        Assert.Equal(tableName, planned.TableName);
        Assert.Equal(expected == ConfigRepairClassification.AutoRepair, plan.AutoRepairFindings.Count == 1);
        Assert.Equal(expected == ConfigRepairClassification.ConfirmRequired, plan.ConfirmRequiredFindings.Count == 1);
        Assert.Equal(expected == ConfigRepairClassification.Refuse, plan.RefusedFindings.Count == 1);
        Assert.False(string.IsNullOrWhiteSpace(fixture));
    }

    /// <summary>
    /// The newer-version refusal is the one row whose remedy is the add-in update rather
    /// than a repair: it is refused, never auto-repairable, and never confirmation-gated.
    /// </summary>
    [Fact]
    public void A_newer_schema_is_refused_and_never_repairable()
    {
        ConfigIntegrityPlan plan = ConfigIntegrityPlan.Build(
            [Finding(ConfigIntegrityFindingKind.SchemaVersionNewer, null)]);

        Assert.Single(plan.RefusedFindings);
        Assert.Empty(plan.AutoRepairFindings);
        Assert.Empty(plan.ConfirmRequiredFindings);
    }

    /// <summary>
    /// A recovery refusal is a typed, zero-mutation outcome: every mutation flag is
    /// false, so the snapshot that follows is identical.
    /// </summary>
    [Theory]
    [InlineData(WorkbookRecoveryRefusalReason.TargetProtected)]
    [InlineData(WorkbookRecoveryRefusalReason.ConfigurationAmbiguous)]
    [InlineData(WorkbookRecoveryRefusalReason.ConfigurationNameCollision)]
    [InlineData(WorkbookRecoveryRefusalReason.DateSystemUnsupported)]
    public void A_failed_recovery_reports_its_typed_refusal_and_changes_nothing(
        WorkbookRecoveryRefusalReason refusal)
    {
        WorkbookRecoveryOutcome outcome = WorkbookRecoveryOutcome.Refused(refusal);

        Assert.Equal(refusal, outcome.Refusal);
        Assert.False(outcome.Changed);
        Assert.False(outcome.TableRebuilt);
        Assert.False(outcome.TableStructureRepaired);
        Assert.False(outcome.ConfigurationCreated);
        Assert.False(outcome.ConfigurationRenamed);
        Assert.False(outcome.TableRenamed);
        Assert.False(outcome.GanttSheetCreated);
        Assert.Equal(0, outcome.AdoptedRowCount);
    }

    /// <summary>
    /// The inspection carries the same typed refusal before any recovery is attempted,
    /// which is the state the command presents without calling <c>Recover</c>.
    /// </summary>
    [Fact]
    public void A_refused_inspection_names_the_typed_refusal_and_needs_no_recovery()
    {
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
            Refusal: WorkbookRecoveryRefusalReason.ConfigurationAmbiguous);

        Assert.Equal(WorkbookRecoveryRefusalReason.ConfigurationAmbiguous, inspection.Refusal);
        Assert.False(inspection.NeedsRecovery);
        Assert.False(inspection.NeedsConfigurationRecovery);
        Assert.False(inspection.NeedsConfigurationRename);
        Assert.False(inspection.NeedsTableRename);
        Assert.False(inspection.NeedsGanttSheet);
    }

    private static ConfigIntegrityFinding Finding(ConfigIntegrityFindingKind kind, string? tableName) =>
        new(kind, "fixture: " + kind, tableName);
}
