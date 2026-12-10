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
    GanttChartRef? chart = null,
    Func<string, IDisposable>? stageScope = null
) : IConfigRepairer
{
    /// <summary>
    /// The optional R9.2 diagnostic-scope factory, invoked around each real repair operation;
    /// null keeps every operation stage-free. The tokens are the closed-table
    /// <c>repair.config</c> and <c>repair.shapes</c>.
    /// </summary>
    private readonly Func<string, IDisposable>? _stageScope = stageScope;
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
    /// The protection port this repair reads and writes, scoped to the chart being repaired.
    /// </summary>
    /// <remarks>
    /// The same instance backs the release window and the two protection reads below, so "is the
    /// chart's sheet still protected" is asked of the sheet the window just released. Before
    /// 2026-11-30 the repair asked the active-sheet guard instead, which refuses a duplicated chart
    /// forever: the window released the FIRST chart's sheet and the guard kept reading the
    /// duplicate's (owner report: Fix refused on a second Gantt sheet).
    /// </remarks>
    private readonly IWorksheetProtectionPort _protectionPort =
        protectionPort ?? new ExcelWorksheetProtectionPort(application);

    /// <summary>
    /// The release window this repair runs inside when the target is protected, built once.
    /// </summary>
    /// <remarks>
    /// <b>Built once, not per call.</b> The window is re-entrant by depth, so reusing it keeps the
    /// release/re-protect at the outermost boundary. It is created over <see cref="_protectionPort"/>,
    /// so the release and the two protection reads below are the same port asking about the same
    /// chart. Its arming state is a private, never-armed instance: the repair must release whatever
    /// protection it finds and put back exactly what it found, so the session's "is this ours" fact is
    /// the wrong question here and asking it would make the release depend on whether a refresh had
    /// already run in this session.
    /// </remarks>
    private WorksheetProtectionWindow? _releaseWindow;

    /// <summary>
    /// Returns the release window, building it on first use over the same port.
    /// </summary>
    /// <returns>The window this repair releases and re-applies protection through.</returns>
    /// <remarks>
    /// A method rather than a lazy property so the window is built once per repairer, over
    /// <see cref="_protectionPort"/>, without a mutable property the style rules can rewrite into an
    /// auto-property and thereby lose the lazy construction.
    /// </remarks>
    private WorksheetProtectionWindow ReleaseWindow() =>
        _releaseWindow ??= new WorksheetProtectionWindow(_protectionPort, new ProtectionArmingState(), _chart);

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
        // The sheet question is then refined to the chart this repair acts on: the guard's
        // Query() reads the workbook's ACTIVE sheet, which is a different sheet the moment the
        // user repairs a duplicate.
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

        if (_chart is not null)
        {
            protection = ChartSheetProtection();
        }

        // A protected worksheet is released around the repair itself, not refused: the workbook Fix
        // exists to repair is the one a previous session left protected, and demanding a manual
        // unprotect first made the command unusable on it (owner report 2026-11-21). The second read
        // is what keeps a protection the window cannot release (a password we do not have) a
        // refusal, and it happens before any write. Both the window and the read name the chart.
        using IDisposable? release = protection == ProtectionGuardOutcome.SheetProtected
            ? ReleaseWindow().Open(repairCells: true, releaseForeignProtection: true)
            : null;
        if (release is not null)
        {
            ProtectionGuardOutcome surviving = _chart is not null
                ? ChartSheetProtection()
                : _protectionGuard.Query();
            if (surviving != ProtectionGuardOutcome.NotProtected)
            {
                return ConfigRepairOutcome.Refused(ConfigRepairRefusalReason.TargetProtected);
            }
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
            ConfigWriteOutcome additiveOutcome;
            using (EnterStage("repair.config"))
            {
                additiveOutcome = _catalogueWriter.UpgradeAdditiveSchema();
            }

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
            ConfigWriteOutcome catalogueOutcome;
            using (EnterStage("repair.config"))
            {
                catalogueOutcome = _catalogueWriter.Write();
            }

            if (!catalogueOutcome.Succeeded)
            {
                return ConfigRepairOutcome.Refused(ConfigRepairRefusalReason.CatalogueWriteRefused);
            }

            repaired++;
        }

        if (plan.Findings.Any(finding => finding.Kind == ConfigIntegrityFindingKind.WrongVisibility))
        {
            ConfigSheetVisibilityRepairOutcome visibility;
            using (EnterStage("repair.config"))
            {
                visibility = _visibilityRepairer.Repair();
            }

            if (!visibility.Succeeded)
            {
                return ConfigRepairOutcome.Refused(ConfigRepairRefusalReason.VisibilityRepairFailed);
            }

            repaired++;
        }

        // R9.2: the sheet-side repairs after the configuration writes are repair.shapes. The
        // split is the configuration sheet's own contents (repair.config) versus the chart
        // sheet's table/anchor/identity and chart-scoped settings (repair.shapes).
        if (plan.Findings.Any(finding => finding.Kind == ConfigIntegrityFindingKind.PlotAnchorDisagreement))
        {
            PlotAnchorRepairOutcome anchor;
            using (EnterStage("repair.shapes"))
            {
                anchor = _plotAnchorRepairer.Repair(_chart);
            }

            if (!anchor.Succeeded)
            {
                return ConfigRepairOutcome.Refused(ConfigRepairRefusalReason.PlotAnchorRepairFailed);
            }

            repaired++;
        }

        if (plan.Findings.Any(finding => finding.Kind == ConfigIntegrityFindingKind.IdentityDamage))
        {
            GanttRowIdentityRepairOutcome identity;
            using (EnterStage("repair.shapes"))
            {
                identity = _identityRepairer.Repair(_chart);
            }

            if (identity.Refusal is not null)
            {
                return ConfigRepairOutcome.Refused(ConfigRepairRefusalReason.IdentityRepairFailed);
            }

            repaired += identity.RepairedCount;
        }

        if (plan.Findings.Any(finding => finding.Kind == ConfigIntegrityFindingKind.ChartIdAmbiguous))
        {
            GanttChartIdentityRepairOutcome chartIdentity;
            using (EnterStage("repair.shapes"))
            {
                chartIdentity = _chartIdentityRepairer.Repair();
            }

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
            OrphanChartSettingsPruneOutcome prune;
            using (EnterStage("repair.shapes"))
            {
                prune = _orphanSettingsPruner.Prune();
            }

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
            // caller allowed to replace that stale target. It stays last in the order
            // and writes configuration, so it refines the stage back to repair.config.
            TypeOptionsMaterialiseOutcome typeOptions;
            using (EnterStage("repair.config"))
            {
                typeOptions = _typeOptionsMaterialiser.MaterialiseForRepair();
            }

            if (!typeOptions.Succeeded)
            {
                return ConfigRepairOutcome.Refused(ConfigRepairRefusalReason.TypeOptionsUnavailable);
            }
        }

        return ConfigRepairOutcome.Ok(repaired, 0, plan.QuarantinedFindings.Count);
    }

    /// <summary>Enters one closed-table repair stage, or returns null when no sink is wired.</summary>
    /// <param name="stage">The code-owned stage token.</param>
    /// <returns>The scope to dispose with <c>using</c>, or null.</returns>
    private IDisposable? EnterStage(string stage) => _stageScope?.Invoke(stage);

    /// <summary>
    /// Reads the protection state of the chart this repair acts on.
    /// </summary>
    /// <returns>
    /// <see cref="ProtectionGuardOutcome.SheetProtected"/> when the chart's worksheet is
    /// protected, <see cref="ProtectionGuardOutcome.NoActiveWorkbook"/> when it cannot be
    /// resolved, and <see cref="ProtectionGuardOutcome.NotProtected"/> otherwise.
    /// </returns>
    /// <remarks>
    /// Read through the same port the release window used, so the question and the release cannot
    /// disagree about which sheet they mean. The port resolves the chart itself; a chart whose sheet
    /// is gone reads as "no active workbook", which refuses rather than repairing a chart that is
    /// no longer there.
    /// </remarks>
    private ProtectionGuardOutcome ChartSheetProtection()
    {
        WorksheetProtectionState? state = _protectionPort.Read(_chart);
        return state switch
        {
            null => ProtectionGuardOutcome.NoActiveWorkbook,
            { ContentsProtected: false, ShapesProtected: false } => ProtectionGuardOutcome.NotProtected,
            _ => ProtectionGuardOutcome.SheetProtected,
        };
    }
}
