using GanttCreator.Core;
using GanttCreator.Core.ConfigIntegrity;

namespace GanttCreator.Office;

/// <summary>Excel adapter for approved configuration repair plans.</summary>
/// <remarks>
/// <para>
/// The adapter composes the existing catalogue writer, TypeOptions materialiser, and deferred repair
/// ports rather than duplicating their mutation logic.
/// </para>
/// <para>
/// <b>Protection (ADR-0011 amendment 2026-11-21).</b> A protected Gantt worksheet is released for the
/// duration of the repair and re-protected afterwards. The protection a reopened workbook carries is
/// not the current session's arming — <c>UserInterfaceOnly</c> is not persisted — so the window is
/// asked to release foreign protection, and a protection it cannot release (a password the add-in does
/// not have) still refuses before any write.
/// </para>
/// </remarks>
public class ExcelConfigRepairer(
    object? application,
    IConfigCatalogueWriter? catalogueWriter = null,
    ITypeOptionsMaterialiser? typeOptionsMaterialiser = null,
    IWorksheetProtectionGuard? protectionGuard = null,
    IPlotAnchorRepairer? plotAnchorRepairer = null,
    IGanttRowIdentityRepairer? identityRepairer = null,
    IConfigSheetVisibilityRepairer? visibilityRepairer = null,
    IWorksheetProtectionPort? protectionPort = null,
    IGanttChartIdentityRepairer? chartIdentityRepairer = null,
    IOrphanChartSettingsPruner? orphanSettingsPruner = null,
    GanttChartRef? chart = null
) : IConfigRepairer
{
    /// <summary>
    /// The chart whose table/anchor/identity this repair may touch, or <see langword="null"/> for
    /// the first-match default.
    /// </summary>
    /// <remarks>
    /// Fix acts on the active chart sheet only (owner report 2026-11-30). The configuration
    /// catalogues, the configuration sheet's visibility, ambiguous chart identities and orphaned
    /// settings are workbook-level damage with no owning sheet row, so those steps stay workbook-wide;
    /// every step that writes a chart sheet names this chart.
    /// </remarks>
    private readonly GanttChartRef? _chart = chart;
    private readonly IConfigCatalogueWriter _catalogueWriter =
        catalogueWriter ?? new ExcelConfigCatalogueWriter(application, protectionGuard);
    private readonly ITypeOptionsMaterialiser _typeOptionsMaterialiser =
        typeOptionsMaterialiser ?? new ExcelTypeOptionsMaterialiser(application, catalogueReader: null, protectionGuard, chart);
    private readonly IPlotAnchorRepairer _plotAnchorRepairer =
        plotAnchorRepairer ?? new ExcelPlotAnchorRepairer(application, protectionGuard);
    private readonly IGanttRowIdentityRepairer _identityRepairer =
        identityRepairer ?? new ExcelGanttRowIdentityRepairer(application, protectionGuard);
    private readonly IConfigSheetVisibilityRepairer _visibilityRepairer =
        visibilityRepairer ?? new ExcelConfigSheetVisibilityRepairer(application, protectionGuard);
    private readonly IGanttChartIdentityRepairer _chartIdentityRepairer =
        chartIdentityRepairer ?? new ExcelGanttChartIdentityRepairer(application, protectionGuard: protectionGuard);
    private readonly IOrphanChartSettingsPruner _orphanSettingsPruner =
        orphanSettingsPruner ?? new ExcelOrphanChartSettingsPruner(application, protectionGuard: protectionGuard);
    private readonly IWorksheetProtectionGuard _protectionGuard = protectionGuard ?? new ExcelWorksheetProtectionGuard(application);

    /// <summary>
    /// The release window this repair runs inside when the target is protected.
    /// </summary>
    /// <remarks>
    /// Its arming state is deliberately a private, never-armed instance: the repair must release
    /// whatever protection it finds and put back exactly what it found, so the session's "is this ours"
    /// fact is the wrong question here and asking it would make the release depend on whether a
    /// refresh had already run in this session.
    /// </remarks>
    private readonly WorksheetProtectionWindow _protectionWindow = new(
        protectionPort ?? new ExcelWorksheetProtectionPort(application),
        new ProtectionArmingState());

    /// <inheritdoc />
    public ConfigRepairOutcome Repair(ConfigIntegrityPlan plan, bool confirmRequiredChanges)
    {
        ArgumentNullException.ThrowIfNull(plan);

        if (plan.RefusedFindings.Count > 0)
        {
            return ConfigRepairOutcome.Refused(ConfigRepairRefusalReason.PlanRefused);
        }

        int confirmCount = plan.ConfirmRequiredFindings.Count;
        if (confirmCount > 0 && !confirmRequiredChanges)
        {
            return ConfigRepairOutcome.Ok(0, confirmCount, plan.QuarantinedFindings.Count);
        }

        // The shared protection guard is intentionally the first operation in
        // this mutating entry point. Delegated adapters repeat it for direct callers.
        ProtectionGuardOutcome protection = _protectionGuard.Query();
        if (protection is ProtectionGuardOutcome.NoActiveWorkbook
            or ProtectionGuardOutcome.WorkbookStructureProtected)
        {
            return ConfigRepairOutcome.Refused(
                protection == ProtectionGuardOutcome.NoActiveWorkbook
                    ? ConfigRepairRefusalReason.NoActiveWorkbook
                    : ConfigRepairRefusalReason.TargetProtected
            );
        }

        // A protected worksheet is released around the repair itself, not refused: the workbook Fix
        // exists to repair is the one a previous session left protected, and demanding a manual
        // unprotect first made the command unusable on it (owner report 2026-11-21). The second guard
        // query is what keeps a protection the window cannot release (a password we do not have) a
        // refusal, and it happens before any write.
        using IDisposable? release = protection == ProtectionGuardOutcome.SheetProtected
            ? _protectionWindow.Open(repairCells: true, releaseForeignProtection: true)
            : null;
        if (release is not null && _protectionGuard.Query() != ProtectionGuardOutcome.NotProtected)
        {
            return ConfigRepairOutcome.Refused(ConfigRepairRefusalReason.TargetProtected);
        }

        int repaired = 0;

        // ADR-0073: a one-step settings-only bump is repaired narrowly, so the
        // full catalogue rewrite is skipped even though the hash also mismatches.
        // Any STRUCTURAL catalogue finding means the damage is not provably
        // additive, so the structural path below owns it. Unrelated findings —
        // the plot anchor disagreement the checker almost always reports beside
        // an additive bump, visibility, identity — must not disable the narrow
        // pass: requiring the whole plan to be additive made Fix repair only the
        // anchor and leave the schema finding for the next check, so the owner's
        // "1 repaired" never made the workbook readable (owner report 2026-11-29).
        bool additiveRepair = plan.Findings.Any(
                finding => finding.Kind == ConfigIntegrityFindingKind.SchemaVersionOlderAdditive)
            && plan.Findings.All(finding => finding.Kind is not (
                ConfigIntegrityFindingKind.CatalogueTableMissing
                or ConfigIntegrityFindingKind.CatalogueTableCorrupt
                or ConfigIntegrityFindingKind.SchemaVersionOlder
                or ConfigIntegrityFindingKind.UserStyleQuarantined));
        if (additiveRepair)
        {
            ConfigWriteOutcome additiveOutcome = _catalogueWriter.UpgradeAdditiveSchema();
            if (!additiveOutcome.Succeeded)
            {
                return ConfigRepairOutcome.Refused(ConfigRepairRefusalReason.CatalogueWriteRefused);
            }

            // The upgrade is idempotent, so a workbook that was already at the current version
            // succeeds having written nothing. Counting that would tell the user a repair
            // happened when none did (owner report 2026-11-27).
            if (additiveOutcome.Changed)
            {
                repaired++;
            }
        }

        bool catalogueRepair = !additiveRepair
            && plan.Findings.Any(finding =>
                finding.Kind
                    is ConfigIntegrityFindingKind.CatalogueTableMissing
                        or ConfigIntegrityFindingKind.CatalogueTableCorrupt
                        or ConfigIntegrityFindingKind.CatalogueHashMismatch
                        or ConfigIntegrityFindingKind.SchemaVersionOlder
                        or ConfigIntegrityFindingKind.UserStyleQuarantined
            );
        if (catalogueRepair)
        {
            ConfigWriteOutcome catalogueOutcome = _catalogueWriter.Write();
            if (!catalogueOutcome.Succeeded)
            {
                return ConfigRepairOutcome.Refused(ConfigRepairRefusalReason.CatalogueWriteRefused);
            }

            repaired++;
        }

        if (plan.Findings.Any(finding => finding.Kind == ConfigIntegrityFindingKind.WrongVisibility))
        {
            ConfigSheetVisibilityRepairOutcome visibility = _visibilityRepairer.Repair();
            if (!visibility.Succeeded)
            {
                return ConfigRepairOutcome.Refused(ConfigRepairRefusalReason.VisibilityRepairFailed);
            }

            repaired++;
        }

        if (plan.Findings.Any(finding => finding.Kind == ConfigIntegrityFindingKind.PlotAnchorDisagreement))
        {
            PlotAnchorRepairOutcome anchor = _plotAnchorRepairer.Repair(_chart);
            if (!anchor.Succeeded)
            {
                return ConfigRepairOutcome.Refused(ConfigRepairRefusalReason.PlotAnchorRepairFailed);
            }

            repaired++;
        }

        if (plan.Findings.Any(finding => finding.Kind == ConfigIntegrityFindingKind.IdentityDamage))
        {
            GanttRowIdentityRepairOutcome identity = _identityRepairer.Repair(_chart);
            if (identity.Refusal is not null)
            {
                return ConfigRepairOutcome.Refused(ConfigRepairRefusalReason.IdentityRepairFailed);
            }

            repaired += identity.RepairedCount;
        }

        if (plan.Findings.Any(finding => finding.Kind == ConfigIntegrityFindingKind.ChartIdAmbiguous))
        {
            GanttChartIdentityRepairOutcome chartIdentity = _chartIdentityRepairer.Repair();
            if (!chartIdentity.Succeeded)
            {
                return ConfigRepairOutcome.Refused(ConfigRepairRefusalReason.ChartIdentityRepairFailed);
            }

            repaired += chartIdentity.RepairedCount;
        }

        // ADR-0078 D11: confirmed removal of the overrides and highlight names of charts no sheet
        // carries. It runs last, so a repair earlier in the plan cannot make a chart disappear
        // between detection and pruning.
        if (plan.Findings.Any(finding => finding.Kind == ConfigIntegrityFindingKind.OrphanChartSettings))
        {
            OrphanChartSettingsPruneOutcome prune = _orphanSettingsPruner.Prune();
            if (!prune.Succeeded)
            {
                return ConfigRepairOutcome.Refused(ConfigRepairRefusalReason.OrphanChartSettingsPruneFailed);
            }

            repaired += prune.PrunedCount;
        }

        if (plan.Findings.Any(finding => finding.Kind == ConfigIntegrityFindingKind.TypeOptionsMissing))
        {
            // The repair path owns the catalogue rewrite that can leave the
            // TypeOptions name pointing at the previous range, so it is the one
            // caller allowed to replace that stale target.
            TypeOptionsMaterialiseOutcome typeOptions = _typeOptionsMaterialiser.MaterialiseForRepair();
            if (!typeOptions.Succeeded)
            {
                return ConfigRepairOutcome.Refused(ConfigRepairRefusalReason.TypeOptionsUnavailable);
            }
        }

        return ConfigRepairOutcome.Ok(repaired, 0, plan.QuarantinedFindings.Count);
    }
}
