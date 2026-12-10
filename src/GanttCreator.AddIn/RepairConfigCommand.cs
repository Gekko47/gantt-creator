using System.Globalization;
using GanttCreator.Core;
using GanttCreator.Core.ConfigIntegrity;
using GanttCreator.Office;

namespace GanttCreator.AddIn;

/// <summary>Runs the explicit configuration integrity check and repair workflow.</summary>
internal static class RepairConfigCommand
{
    /// <summary>The message shown when a healthy workbook has nothing to repair.</summary>
    internal const string NothingToRepairMessage =
        "Nothing to repair: the Gantt table and configuration are already healthy.";

    /// <summary>The message shown when the user declines the recovery confirmation.</summary>
    internal const string CancelledMessage = "Repair cancelled. Nothing was changed.";

    /// <summary>Runs the production repair command in the current Excel session.</summary>
    internal static void RunForExcel()
    {
        object application = ExcelDna.Integration.ExcelDnaUtil.Application;
        Action<string> trace = CommandBoundary.Instance.WriteTechnicalRecord;

        // ADR-0078 D4 and owner report 2026-11-30: Fix acts on the chart sheet the user is on.
        // From any other sheet it presents one sentence and touches nothing — it never inspects,
        // recreates or repairs another chart.
        if (!RefreshSheetCommand.TryResolveCommandChart(
                application, CommandErrorDialog.Show, out GanttChartRef? chart))
        {
            return;
        }

        // One protection window for the whole sequence (owner report 2026-11-27). Recovery, the
        // column-visibility re-apply, the catalogue write and the anchor repair each refuse a
        // protected target instead of writing through it, so a window opened inside one adapter
        // only moved the wall: the user had to unlock, unhide, then press Fix two or three times.
        // The window covers the visible Gantt sheet and the configuration sheet, and is restored
        // on every exit path.
        Run(
            new ExcelConfigIntegrityChecker(application, chart: chart),
            // The port carries the live log sink, so a repair that had to release the sheet's
            // protection leaves the same `gantt.protection window …` lines the refresh does.
            // The host's catalogue writer is reused because it carries the rolling log: the
            // adapter's default writer has no sink, so a host-rejected write discarded its
            // exception, HRESULT and table progress with the typed refusal (live 2026-11-24,
            // where Fix failed with no record at all).
            new ExcelConfigRepairer(
                application,
                catalogueWriter: RibbonStateService.Instance.GetCatalogueWriter(),
                protectionPort: new ExcelWorksheetProtectionPort(
                    application,
                    CommandBoundary.Instance.WriteTechnicalRecord),
                chart: chart,
                stageScope: stage => CommandBoundary.Instance.EnterStage(stage)),
            CommandErrorDialog.Confirm,
            CommandErrorDialog.Show,
            new ExcelWorkbookRecovery(application, trace: trace, chart: chart),
            RibbonStateService.Instance.ScheduleAutomaticRefresh,
            trace,

            // The scope names the chart, so the release covers the sheet the repair will read.
            // Without it Fix released the first chart's sheet and then refused the duplicate.
            () => WorkbookRepairProtectionScope.Open(application, trace, chart: chart),
            CommandBoundary.Instance);
    }

    /// <summary>Runs one injected inspect → recover → check → plan → confirmation → repair flow.</summary>
    /// <param name="checker">The read-only integrity checker.</param>
    /// <param name="repairer">The plan-constrained repairer.</param>
    /// <param name="confirm">Asks the user to approve a confirm-required change.</param>
    /// <param name="presenter">Receives the summary or typed refusal message.</param>
    /// <param name="recovery">The structural table recovery port, or null to keep the legacy flow.</param>
    /// <param name="onChanged">Schedules one coalesced automatic refresh after a mutation.</param>
    /// <param name="trace">
    /// Receives one outcome record per terminal path, or null to discard it. Without it a repair
    /// that presents a refusal leaves no log line, which is what made the live 2026-11-24 Fix
    /// failure undiagnosable.
    /// </param>
    /// <param name="openProtectionScope">
    /// Opens the one protection window the whole sequence runs inside, or null when the caller
    /// owns no worksheets. Disposed on every exit path, including "nothing to repair" and every
    /// refusal: the stages refuse a protected target rather than writing through it, so the
    /// release has to cover the sequence rather than one adapter.
    /// </param>
    /// <param name="boundary">
    /// The boundary that owns the R9.2 stage scopes, or null for the host-free path.
    /// Production passes <see cref="CommandBoundary.Instance"/>.
    /// </param>
    internal static void Run(
        IConfigIntegrityChecker checker,
        IConfigRepairer repairer,
        Func<string, bool> confirm,
        Action<string> presenter,
        IWorkbookRecovery? recovery = null,
        Action? onChanged = null,
        Action<string>? trace = null,
        Func<IDisposable?>? openProtectionScope = null,
        CommandBoundary? boundary = null
    )
    {
        ArgumentNullException.ThrowIfNull(checker);
        ArgumentNullException.ThrowIfNull(repairer);
        ArgumentNullException.ThrowIfNull(confirm);
        ArgumentNullException.ThrowIfNull(presenter);

        using IDisposable? protectionScope = openProtectionScope?.Invoke();
        RunWithinScope(checker, repairer, confirm, presenter, recovery, onChanged, trace, boundary);
    }

    private static void RunWithinScope(
        IConfigIntegrityChecker checker,
        IConfigRepairer repairer,
        Func<string, bool> confirm,
        Action<string> presenter,
        IWorkbookRecovery? recovery,
        Action? onChanged,
        Action<string>? trace,
        CommandBoundary? boundary
    )
    {
        WorkbookRecoveryInspection? inspection = null;
        WorkbookRecoveryOutcome? recoveryOutcome = null;
        if (recovery is not null)
        {
            // R9.2: the recovery decision and the rebuild are the repair.recover stage. LastStage
            // survives the unwind, so the confirmation dialog that follows Inspect also records
            // repair.recover when it is the operation that fails.
            using (boundary?.EnterStage("repair.recover"))
            {
                inspection = recovery.Inspect();
            }

            if (inspection.Refusal is { } recoveryRefusal)
            {
                Trace(trace, "gantt.repair recovery refused=" + recoveryRefusal);
                CommandBoundary.SafePresent(presenter, TranslateRecoveryRefusal(recoveryRefusal));
                return;
            }

            if (inspection.NeedsRecovery)
            {
                bool confirmed =
                    !inspection.RequiresConfirmation
                    || confirm(
                        inspection.ConfirmationMessage
                        ?? "Fix will rebuild the Gantt table. Continue?");
                if (!confirmed)
                {
                    Trace(trace, "gantt.repair cancelled");
                    CommandBoundary.SafePresent(presenter, CancelledMessage);
                    return;
                }

                using (boundary?.EnterStage("repair.recover"))
                {
                    recoveryOutcome = recovery.Recover(inspection, confirmed);
                }

                if (recoveryOutcome.Refusal is { } failedRecovery)
                {
                    Trace(trace, "gantt.repair recovery refused=" + failedRecovery);
                    CommandBoundary.SafePresent(presenter, TranslateRecoveryRefusal(failedRecovery));
                    return;
                }
            }
        }

        ConfigIntegrityCheckOutcome check;
        using (boundary?.EnterStage("repair.check"))
        {
            check = checker.Check();
        }

        if (check.Refusal is not null)
        {
            Trace(trace, "gantt.repair check refused=" + check.Refusal.Value);
            CommandBoundary.SafePresent(presenter, TranslateRefusal(check.Refusal.Value));
            return;
        }

        ConfigIntegrityPlan plan;
        using (boundary?.EnterStage("repair.plan"))
        {
            plan = ConfigIntegrityPlan.Build(check.Findings);
        }

        if (plan.Findings.Count == 0)
        {
            TraceOutcome(trace, repaired: 0, skipped: 0, refused: 0, quarantined: 0);
            CommandBoundary.SafePresent(presenter, BuildNoRepairSummary(inspection, recoveryOutcome));
            ScheduleRefreshIfChanged(onChanged, recoveryOutcome, repaired: 0);
            return;
        }

        int confirmCount = plan.ConfirmRequiredFindings.Count;
        if (plan.RefusedFindings.Count > 0)
        {
            TraceOutcome(
                trace,
                repaired: 0,
                skipped: 0,
                refused: plan.RefusedFindings.Count,
                quarantined: plan.QuarantinedFindings.Count);
            CommandBoundary.SafePresent(
                presenter,
                BuildSummaryWithRecovery(
                    inspection,
                    recoveryOutcome,
                    0,
                    0,
                    plan.RefusedFindings.Count,
                    plan.QuarantinedFindings.Count));
            ScheduleRefreshIfChanged(onChanged, recoveryOutcome, repaired: 0);
            return;
        }

        bool confirmedRepair =
            confirmCount == 0
            || confirm(BuildConfirmation(confirmCount, plan.QuarantinedFindings.Count));
        // R9.2: the live repairer refines this outer repair.config stage to repair.config or
        // repair.shapes as it enters each real operation; the outer scope is the default for a
        // failure raised before the first refinement (for example the protection guard).
        ConfigRepairOutcome outcome;
        using (boundary?.EnterStage("repair.config"))
        {
            outcome = repairer.Repair(plan, confirmedRepair);
        }

        if (outcome.Refusal is not null)
        {
            Trace(trace, "gantt.repair refused=" + outcome.Refusal.Value);
            CommandBoundary.SafePresent(presenter, TranslateRefusal(outcome.Refusal.Value));
            ScheduleRefreshIfChanged(onChanged, recoveryOutcome, repaired: 0);
            return;
        }

        TraceOutcome(
            trace,
            outcome.RepairedCount,
            outcome.ConfirmationSkippedCount,
            outcome.RefusedCount,
            outcome.QuarantinedCount);
        CommandBoundary.SafePresent(
            presenter,
            BuildSummaryWithRecovery(
                inspection,
                recoveryOutcome,
                outcome.RepairedCount,
                outcome.ConfirmationSkippedCount,
                outcome.RefusedCount,
                outcome.QuarantinedCount));
        ScheduleRefreshIfChanged(onChanged, recoveryOutcome, outcome.RepairedCount);
    }

    private static void Trace(Action<string>? trace, string record) => trace?.Invoke(record);

    private static void TraceOutcome(
        Action<string>? trace,
        int repaired,
        int skipped,
        int refused,
        int quarantined) =>
        Trace(
            trace,
            string.Create(
                CultureInfo.InvariantCulture,
                $"gantt.repair outcome repaired={repaired} confirm-skipped={skipped} refused={refused} quarantined={quarantined}"));

    private static void ScheduleRefreshIfChanged(
        Action? onChanged,
        WorkbookRecoveryOutcome? recoveryOutcome,
        int repaired)
    {
        if (onChanged is null)
        {
            return;
        }

        if (recoveryOutcome?.Changed == true || repaired > 0)
        {
            onChanged();
        }
    }

    private static string BuildNoRepairSummary(
        WorkbookRecoveryInspection? inspection,
        WorkbookRecoveryOutcome? recoveryOutcome) =>
        recoveryOutcome?.Changed == true
            ? BuildRecoveryPrefix(inspection, recoveryOutcome)
                + "The configuration needed no repair."
            : NothingToRepairMessage;

    private static string BuildSummaryWithRecovery(
        WorkbookRecoveryInspection? inspection,
        WorkbookRecoveryOutcome? recoveryOutcome,
        int repaired,
        int skipped,
        int refused,
        int quarantined)
    {
        string prefix = BuildRecoveryPrefix(inspection, recoveryOutcome);

        return repaired == 0 && skipped == 0 && refused == 0 && quarantined == 0
            ? prefix + "The configuration needed no repair."
            : prefix + BuildSummary(repaired, skipped, refused, quarantined);
    }

    private static string BuildRecoveryPrefix(
        WorkbookRecoveryInspection? inspection,
        WorkbookRecoveryOutcome? recoveryOutcome)
    {
        List<string> parts = [];
        if (recoveryOutcome?.GanttSheetCreated == true)
        {
            parts.Add("Created a new empty Gantt worksheet from the stored configuration.");
        }

        if (recoveryOutcome?.ConfigurationCreated == true)
        {
            parts.Add("Recreated _GanttCreatorConfig from code defaults.");
        }

        if (recoveryOutcome?.ConfigurationRenamed == true)
        {
            parts.Add("Restored the _GanttCreatorConfig worksheet name.");
        }

        if (recoveryOutcome?.TableRenamed == true)
        {
            parts.Add("Renamed the Gantt table to tblGanttData.");
        }

        if (recoveryOutcome?.TableRebuilt == true)
        {
            string sheet = inspection?.TargetSheetName ?? "the Gantt worksheet";
            parts.Add(
                string.Create(
                    CultureInfo.InvariantCulture,
                    $"Rebuilt tblGanttData on '{sheet}' and adopted {recoveryOutcome.AdoptedRowCount} row(s)."));
        }

        if (recoveryOutcome?.TableStructureRepaired == true)
        {
            parts.Add("Restored the Gantt table structure.");
        }

        return parts.Count == 0 ? string.Empty : string.Join(" ", parts) + " ";
    }

    private static string BuildConfirmation(int confirmCount, int quarantineCount)
    {
        string quarantine =
            quarantineCount == 0
                ? string.Empty
                : $" {quarantineCount} user style row(s) are quarantined and will not be discarded silently.";
        return $"Repair configuration will change {confirmCount} add-in-owned or user-data item(s).{quarantine} Continue?";
    }

    private static string BuildSummary(int repaired, int skipped, int refused, int quarantined) =>
        $"Configuration repair complete: {repaired} repaired, {skipped} skipped, {refused} refused, {quarantined} quarantined.";

    private static string TranslateRecoveryRefusal(WorkbookRecoveryRefusalReason refusal) =>
        refusal switch
        {
            WorkbookRecoveryRefusalReason.NoActiveWorkbook =>
                "Gantt Creator needs an open workbook before it can repair the Gantt table.",
            WorkbookRecoveryRefusalReason.TargetProtected =>
                "The Gantt worksheet or workbook structure is protected, so the table was not repaired. Unprotect it and try Fix again.",
            WorkbookRecoveryRefusalReason.TargetMissing =>
                "Fix could not find the Gantt worksheet. It looks for exactly one worksheet named 'Gantt Data'.",
            WorkbookRecoveryRefusalReason.TargetAmbiguous =>
                "Fix found more than one worksheet named 'Gantt Data', so it could not choose one. Rename the extra sheet and try Fix again.",
            WorkbookRecoveryRefusalReason.TargetHasForeignTable =>
                "The Gantt worksheet already carries a different table, so Fix did not rebuild it. Rename that table to tblGanttData or remove it, then try Fix again.",
            WorkbookRecoveryRefusalReason.HeaderMisaligned =>
                "The Gantt worksheet's header row no longer matches the Gantt Creator schema, so Fix did not overwrite it. Restore the header row or reinitialise a copy of the workbook.",
            WorkbookRecoveryRefusalReason.TableStructureRefused =>
                "The Gantt table's columns are damaged in a way Fix cannot repair without guessing, so nothing was changed. Check the table's header row.",
            WorkbookRecoveryRefusalReason.TableCreateFailed =>
                "Excel refused to create tblGanttData, so the table was not rebuilt. Try again; if it keeps failing, see the Diagnostics dialog.",
            WorkbookRecoveryRefusalReason.HeaderWriteFailed =>
                "Excel refused a header write, so the table was not repaired. Try again; if it keeps failing, see the Diagnostics dialog.",
            WorkbookRecoveryRefusalReason.VerificationFailed =>
                "Fix created the table but could not read it back, so it rolled the change back. Check the sheet and try again.",
            WorkbookRecoveryRefusalReason.DateSystemUnsupported =>
                "This workbook uses the 1904 date system, which Gantt Creator does not support.",
            WorkbookRecoveryRefusalReason.ConfirmationDeclined =>
                CancelledMessage,
            WorkbookRecoveryRefusalReason.ConfigurationNameCollision =>
                "A sheet named '_GanttCreatorConfig' already exists but is not Gantt Creator's configuration, so nothing was changed. Rename that sheet and try Fix again.",
            WorkbookRecoveryRefusalReason.ConfigurationAmbiguous =>
                "Fix found more than one sheet that could be the Gantt Creator configuration, so it changed nothing. Remove the extra sheet and try Fix again.",
            WorkbookRecoveryRefusalReason.ConfigurationCandidateAmbiguous =>
                "A visible sheet carries Gantt Creator configuration tables, so Fix did not create a second configuration. Rename or remove that sheet and try Fix again.",
            WorkbookRecoveryRefusalReason.ConfigurationUnrecognised =>
                "A hidden sheet could be a damaged Gantt Creator configuration, so Fix did not create a second one. Restore its name to '_GanttCreatorConfig' in the Visual Basic Editor and try Fix again.",
            WorkbookRecoveryRefusalReason.ConfigurationRenameFailed =>
                "Excel refused to rename the configuration worksheet, so nothing was changed. Rename it to '_GanttCreatorConfig' in the Visual Basic Editor and try Fix again.",
            WorkbookRecoveryRefusalReason.TableRenameFailed =>
                "Excel refused to rename the Gantt table, so nothing was changed. Rename the table to tblGanttData and try Fix again.",
            WorkbookRecoveryRefusalReason.ConfigurationCreateFailed =>
                "Excel refused to create the Gantt Creator configuration worksheet, so nothing was changed. Try again; if it keeps failing, see the Diagnostics dialog.",
            WorkbookRecoveryRefusalReason.ConfigurationWriteFailed =>
                "The configuration worksheet was created but its catalogues could not be written, so the change was rolled back. Try again; if it keeps failing, see the Diagnostics dialog.",
            WorkbookRecoveryRefusalReason.GanttSheetCreateFailed =>
                "Excel refused to create the Gantt worksheet, so nothing was changed. Try again; if it keeps failing, see the Diagnostics dialog.",
            _ => "Gantt Creator could not repair the Gantt table. See the Diagnostics dialog.",
        };

    private static string TranslateRefusal(ConfigIntegrityCheckRefusalReason refusal) =>
        refusal == ConfigIntegrityCheckRefusalReason.NoActiveWorkbook
            ? "Gantt Creator needs an open workbook before it can check configuration."
            : "Gantt Creator could not check configuration.";

    private static string TranslateRefusal(ConfigRepairRefusalReason refusal) =>
        refusal switch
        {
            ConfigRepairRefusalReason.NoActiveWorkbook => "Gantt Creator needs an open workbook before it can repair configuration.",
            ConfigRepairRefusalReason.TargetProtected =>
                "The worksheet is protected and Gantt Creator could not release that protection (it may carry a password), so no configuration was changed. Remove protection and run Fix again.",
            ConfigRepairRefusalReason.PlanRefused => "Configuration repair was refused because unsafe or unsupported damage was found.",
            ConfigRepairRefusalReason.CatalogueWriteRefused =>
                "Gantt Creator could not safely write the configuration catalogues. No further changes were made.",
            ConfigRepairRefusalReason.VisibilityRepairFailed =>
                "Gantt Creator could not repair the configuration worksheet visibility. No further changes were made.",
            ConfigRepairRefusalReason.PlotAnchorRepairFailed =>
                "Gantt Creator could not repair the plot anchor. No further changes were made.",
            ConfigRepairRefusalReason.IdentityRepairFailed =>
                "Gantt Creator could not safely repair row identity. No further changes were made.",
            ConfigRepairRefusalReason.ChartIdentityRepairFailed =>
                "Gantt Creator could not give a copied chart sheet its own identity. No further changes were made.",
            ConfigRepairRefusalReason.OrphanChartSettingsPruneFailed =>
                "Gantt Creator could not remove the settings of a chart that no longer exists. No further changes were made.",
            ConfigRepairRefusalReason.TypeOptionsUnavailable =>
                "Configuration was repaired, but the Type dropdown could not be prepared. No further changes were made.",
            _ => "Gantt Creator could not repair configuration. See the Diagnostics dialog.",
        };

}
