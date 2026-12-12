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
            CommandBoundary.Instance,

            // R9.4: the same live writer the refresh uses deletes a proven duplicate. The port
            // carries the log sink, so a host refusal leaves a `gantt.repair shape refused=`
            // record instead of disappearing into a typed result.
            shapeWriter: RefreshSheetCommand.CreateLiveShapeWriter(application, trace, chart),

            // The duplicate proof's scene authority: THIS chart's last accepted refresh's
            // identifiers (CR01), valid only while its render is current. A missing set
            // defers the proof; another chart's set is never borrowed.
            currentScenePrimitiveIds: () =>
                RibbonStateService.Instance.TryGetCurrentScenePrimitiveIds(
                    chart,
                    out IReadOnlySet<string> sceneIds)
                    ? sceneIds
                    : null);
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
    /// <param name="shapeWriter">
    /// The live shape port that deletes a strictly proven duplicate, or null when the caller has
    /// none. A null port is legal only when the plan holds no duplicate; otherwise the command
    /// throws before any mutation.
    /// </param>
    /// <param name="currentScenePrimitiveIds">
    /// Returns the last accepted scene's primitive identifiers, or null when no render has been
    /// accepted. Null defers the duplicate proof rather than fabricating a duplicate.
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
        CommandBoundary? boundary = null,
        IShapeWritePort? shapeWriter = null,
        Func<IReadOnlySet<string>?>? currentScenePrimitiveIds = null
    )
    {
        ArgumentNullException.ThrowIfNull(checker);
        ArgumentNullException.ThrowIfNull(repairer);
        ArgumentNullException.ThrowIfNull(confirm);
        ArgumentNullException.ThrowIfNull(presenter);

        using IDisposable? protectionScope = openProtectionScope?.Invoke();
        RunWithinScope(
            checker,
            repairer,
            confirm,
            presenter,
            recovery,
            onChanged,
            trace,
            boundary,
            shapeWriter,
            currentScenePrimitiveIds);
    }

    private static void RunWithinScope(
        IConfigIntegrityChecker checker,
        IConfigRepairer repairer,
        Func<string, bool> confirm,
        Action<string> presenter,
        IWorkbookRecovery? recovery,
        Action? onChanged,
        Action<string>? trace,
        CommandBoundary? boundary,
        IShapeWritePort? shapeWriter,
        Func<IReadOnlySet<string>?>? currentScenePrimitiveIds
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

        ConfigIntegrityPlan rawPlan;
        ShapeOwnershipAssessment assessment;
        using (boundary?.EnterStage("repair.plan"))
        {
            rawPlan = ConfigIntegrityPlan.Build(check.Findings);

            // R9.4 Option C: classify every shape observation against the last accepted scene
            // BEFORE the refusal gate. A proven duplicate is Repairable, so it must not be
            // refused; a candidate that cannot pass the strict proof keeps the existing
            // OwnedShapeWithoutValidTag finding and its Refuse classification.
            assessment = ShapeOwnershipClassifier.Classify(
                check.ShapeObservations,
                ShapeOwnershipTag.Prefix,
                ShapeOwnershipTag.ForPrimitiveId,
                GanttChartContract.CouldBeOwnedPrimitiveName,
                currentScenePrimitiveIds?.Invoke());
        }

        // The full integrity outcome: the raw findings with each proven duplicate's report-only
        // finding removed by exact collection index, plus one OwnedShapeDuplicate finding per duplicate.
        ConfigIntegrityPlan plan = BuildFullPlan(rawPlan, assessment);

        if (plan.Findings.Count == 0)
        {
            TraceOutcome(trace, repaired: 0, skipped: 0, refused: 0, quarantined: 0);
            // CR03: an exact copy with no accepted scene (or a tag absent from it) produces no
            // finding, so the empty plan must carry the deferred remedy and must not claim
            // that nothing needed repair.
            string emptySummary = assessment.DeferredDuplicateChecks > 0
                ? BuildRecoveryPrefix(inspection, recoveryOutcome) + DeferredDuplicateRemedy
                : BuildNoRepairSummary(inspection, recoveryOutcome);
            CommandBoundary.SafePresent(presenter, emptySummary);
            ScheduleRefreshIfChanged(onChanged, recoveryOutcome, repaired: 0);
            return;
        }

        int confirmCount = plan.ConfirmRequiredFindings.Count;
        int duplicateCount = assessment.Duplicates.Count;
        if (plan.RefusedFindings.Count > 0)
        {
            // Any Refuse finding performs ZERO mutations, duplicates included. When the proof
            // was deferred because no render is current, the summary carries the owner-approved
            // remedy so the user knows the one action that makes the duplicate provable.
            TraceOutcome(
                trace,
                repaired: 0,
                skipped: 0,
                refused: plan.RefusedFindings.Count,
                quarantined: plan.QuarantinedFindings.Count);
            string remedy = assessment.DeferredDuplicateChecks > 0
                ? " " + DeferredDuplicateRemedy
                : string.Empty;
            CommandBoundary.SafePresent(
                presenter,
                BuildSummaryWithRecovery(
                    inspection,
                    recoveryOutcome,
                    0,
                    0,
                    plan.RefusedFindings.Count,
                    plan.QuarantinedFindings.Count) + remedy);
            ScheduleRefreshIfChanged(onChanged, recoveryOutcome, repaired: 0);
            return;
        }

        // A null port is legal only when the plan holds no duplicate. This guard runs before
        // the confirmation and before any mutation, so a caller defect cannot repair half the
        // workbook and then throw.
        if (duplicateCount > 0)
        {
            ArgumentNullException.ThrowIfNull(shapeWriter, nameof(shapeWriter));
        }

        bool confirmedRepair =
            (confirmCount == 0 && duplicateCount == 0)
            || confirm(
                BuildConfirmation(confirmCount, plan.QuarantinedFindings.Count, duplicateCount));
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

        // Only after the repairer succeeds and the user confirmed: delete each proven duplicate
        // in descending collection-index order through the narrowly scoped port, so an earlier
        // delete never shifts a pending target's index. A refusal is traced and the next
        // duplicate is still attempted; already deleted duplicates stay deleted (no rollback).
        (int duplicatesRemoved, int duplicatesRefused) = confirmedRepair
            ? DeleteProvenDuplicates(assessment, shapeWriter, trace)
            : (0, 0);
        int duplicatesDeclined = confirmedRepair ? 0 : duplicateCount;

        TraceOutcome(
            trace,
            outcome.RepairedCount,
            outcome.ConfirmationSkippedCount,
            outcome.RefusedCount,
            outcome.QuarantinedCount,
            duplicatesRemoved,
            duplicatesRefused);
        CommandBoundary.SafePresent(
            presenter,
            BuildSummaryWithRecovery(
                inspection,
                recoveryOutcome,
                outcome.RepairedCount,
                outcome.ConfirmationSkippedCount,
                outcome.RefusedCount,
                outcome.QuarantinedCount,
                duplicatesRemoved,
                duplicatesRefused,
                duplicatesDeclined));

        // A duplicate delete schedules no refresh: it is not a configuration change, and the
        // refresh reconciliation remains the sole orphan-delete authority. Only a configuration
        // repair or a structural recovery changes what the chart should show.
        ScheduleRefreshIfChanged(onChanged, recoveryOutcome, outcome.RepairedCount);
    }

    /// <summary>The owner-approved remedy when the duplicate proof had no scene identifiers.</summary>
    internal const string DeferredDuplicateRemedy =
        "Refresh the chart, then run Fix again to repair a duplicated shape.";

    /// <summary>
    /// Builds the full integrity plan: raw findings minus the report-only finding of each proven
    /// duplicate, plus one duplicate finding per proof.
    /// </summary>
    /// <param name="rawPlan">The plan built from the checker's findings.</param>
    /// <param name="assessment">The strict duplicate-proof result.</param>
    /// <returns>The plan the refusal gate, confirmation, repairer, and summary all consume.</returns>
    private static ConfigIntegrityPlan BuildFullPlan(
        ConfigIntegrityPlan rawPlan,
        ShapeOwnershipAssessment assessment)
    {
        // Exact collection-index identity, never the name: the host preserves a custom name
        // through copy/paste, so a same-name damaged shape at another index is not the proven
        // duplicate and must keep its Refuse finding. Never parsing Detail text either.
        HashSet<int> provenDuplicateIndexes = [];
        foreach (OwnedShapeDuplicateFinding duplicate in assessment.Duplicates)
        {
            _ = provenDuplicateIndexes.Add(duplicate.CollectionIndex);
        }

        List<ConfigIntegrityFinding> findings = [];
        foreach (ConfigIntegrityFinding finding in rawPlan.Findings)
        {
            bool excluded = finding.Kind == ConfigIntegrityFindingKind.OwnedShapeWithoutValidTag
                && finding.ShapeCollectionIndex is { } collectionIndex
                && provenDuplicateIndexes.Contains(collectionIndex);
            if (!excluded)
            {
                findings.Add(finding);
            }
        }

        foreach (OwnedShapeDuplicateFinding duplicate in assessment.Duplicates)
        {
            findings.Add(
                new ConfigIntegrityFinding(
                    ConfigIntegrityFindingKind.OwnedShapeDuplicate,
                    $"The shape named '{duplicate.ShapeName}' is a copied duplicate of the owned shape '{duplicate.SurvivorName}' and can be removed by Fix.",
                    ShapeName: duplicate.ShapeName));
        }

        return ConfigIntegrityPlan.Build(findings);
    }

    /// <summary>
    /// Deletes every proven duplicate through the shape port, in descending collection-index
    /// order so an earlier delete never shifts a pending target's index.
    /// </summary>
    /// <param name="assessment">The proven duplicates.</param>
    /// <param name="shapeWriter">The shape port; non-null because the caller guarded it.</param>
    /// <param name="trace">Receives one refusal record per refused duplicate.</param>
    /// <returns>How many duplicates were deleted and how many deletes were refused.</returns>
    private static (int Removed, int Refused) DeleteProvenDuplicates(
        ShapeOwnershipAssessment assessment,
        IShapeWritePort? shapeWriter,
        Action<string>? trace)
    {
        int removed = 0;
        int refused = 0;
        foreach (OwnedShapeDuplicateFinding duplicate in assessment.Duplicates
            .OrderByDescending(d => d.CollectionIndex))
        {
            // Positional identity: the host preserves a custom name through copy/paste, so the
            // duplicate is identified by its collection index and the survivor by the lower one.
            ShapeWriteOutcome outcome = shapeWriter!.DeleteDuplicateOwnedShape(
                duplicate.CollectionIndex,
                duplicate.SurvivorCollectionIndex,
                duplicate.SurvivorName,
                duplicate.ExpectedTag);
            if (outcome.Refusal is { } refusal)
            {
                refused++;
                Trace(
                    trace,
                    string.Create(
                        CultureInfo.InvariantCulture,
                        $"gantt.repair shape refused={duplicate.ShapeName} reason={refusal}"));
                continue;
            }

            removed++;
        }

        return (removed, refused);
    }

    private static void Trace(Action<string>? trace, string record) => trace?.Invoke(record);

    private static void TraceOutcome(
        Action<string>? trace,
        int repaired,
        int skipped,
        int refused,
        int quarantined,
        int duplicatesRemoved = 0,
        int duplicatesRefused = 0) =>
        Trace(
            trace,
            string.Create(
                CultureInfo.InvariantCulture,
                $"gantt.repair outcome repaired={repaired} confirm-skipped={skipped} refused={refused} quarantined={quarantined} duplicates-removed={duplicatesRemoved} duplicates-refused={duplicatesRefused}"));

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
        int quarantined,
        int duplicatesRemoved = 0,
        int duplicatesRefused = 0,
        int duplicatesDeclined = 0)
    {
        string prefix = BuildRecoveryPrefix(inspection, recoveryOutcome);
        string summary = repaired == 0 && skipped == 0 && refused == 0 && quarantined == 0
            ? prefix + "The configuration needed no repair."
            : prefix + BuildSummary(repaired, skipped, refused, quarantined);

        // Only the non-zero parts are appended, and orphan removal is never claimed: the refresh
        // reconciliation is the sole orphan-delete authority.
        if (duplicatesRemoved > 0)
        {
            summary += " " + string.Create(
                CultureInfo.InvariantCulture,
                $"{duplicatesRemoved} duplicate chart shape(s) removed.");
        }

        if (duplicatesRefused > 0)
        {
            summary += " " + string.Create(
                CultureInfo.InvariantCulture,
                $"{duplicatesRefused} duplicate chart shape(s) could not be removed.");
        }

        if (duplicatesDeclined > 0)
        {
            summary += " " + string.Create(
                CultureInfo.InvariantCulture,
                $"{duplicatesDeclined} duplicate chart shape(s) were not removed because the repair was declined.");
        }

        return summary;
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

    private static string BuildConfirmation(int confirmCount, int quarantineCount, int duplicateCount)
    {
        string quarantine =
            quarantineCount == 0
                ? string.Empty
                : $" {quarantineCount} user style row(s) are quarantined and will not be discarded silently.";
        return $"Repair configuration will change {confirmCount} add-in-owned or user-data item(s) and remove {duplicateCount} duplicated chart shape(s).{quarantine} Continue?";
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
