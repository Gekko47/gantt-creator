using System.Text;
using Microsoft.CodeAnalysis;
using Microsoft.CodeAnalysis.CSharp;
using Microsoft.CodeAnalysis.CSharp.Syntax;

namespace GanttCreator.Architecture.Tests;

/// <summary>
/// Enforces ADR-0008 D4 — "the workbook-protection guard is the first check in
/// every mutating adapter" — on the Office adapter sources, and keeps the
/// remaining inline-probe debt visible instead of silent.
/// </summary>
/// <remarks>
/// <para>
/// Four rules, each with a positive control:
/// </para>
/// <list type="number">
/// <item>every Office source file is classified either as a data-mutating
/// adapter or as read-only, so a new adapter file cannot be added without a
/// deliberate classification;</item>
/// <item>data-mutation discovery matches the registered adapters, so an
/// unregistered mutating adapter fails;</item>
/// <item>every registered mutating adapter's entry point consults protection,
/// and the file's first protection read precedes its first data
/// mutation;</item>
/// <item>the mutating adapters that still use their own inline protection
/// probes instead of the shared <c>IWorksheetProtectionGuard</c> port are
/// exactly the declared set, and every declared file is named in
/// <c>docs/KNOWN-LIMITATIONS.md</c> (entry L16).</item>
/// </list>
/// <para>
/// The scan is deliberately source-shape based, not semantic: it matches the
/// bulk cell write (<c>.Value2 =</c>, never a <c>==</c> comparison) and the
/// table/sheet/name creation calls this codebase's adapters use
/// (<see cref="DataMutationPatterns"/>). A future adapter that writes through a
/// different COM shape must be re-reviewed here rather than passing silently.
/// Comments are excluded from matching (token text only), so documentation can
/// neither satisfy nor break a rule.
/// </para>
/// <para>
/// Known gap, deliberately recorded rather than hidden:
/// <c>ExcelGanttValidationReporter</c> writes cell notes and has no protection
/// pre-check. It is not a destructive command under ADR-0008 D1 (it never
/// clears or overwrites user cell content or table geometry, and it preserves
/// user note text verbatim), so it is classified read-only here. Adding a
/// protection refusal to it is a separate decision for its own row.
/// </para>
/// </remarks>
public sealed class ProtectionGuardFirstTests
{
    /// <summary>A file that mutates the visible table or the configuration catalogues.</summary>
    /// <param name="RelativePath">Repo-relative path of the adapter source.</param>
    /// <param name="EntryMethod">The method that must consult protection first.</param>
    private sealed record MutatingAdapter(string RelativePath, string EntryMethod);

    /// <summary>
    /// Every Office adapter that writes cell values, table geometry, sheets, or
    /// defined names. Keep in sync with the sources: the discovery rule fails
    /// when a file mutates without being registered here.
    /// </summary>
    private static readonly MutatingAdapter[] MutatingAdapters =
    [
        new("src/GanttCreator.Office/ExcelWorkbookInitialiser.cs", "Initialise"),
        // R5.17: the recovery adapter writes header cells, creates or deletes the
        // contract table, repairs table columns, and creates the configuration or
        // Gantt worksheet. Recover() consults the shared guard before delegating to
        // any of those mutations; Inspect() remains read-only.
        new("src/GanttCreator.Office/ExcelWorkbookRecovery.cs", "Recover"),
        new("src/GanttCreator.Office/ExcelConfigCatalogueWriter.cs", "Write"),
        new("src/GanttCreator.Office/ExcelGanttValidationReporter.cs", "Report"),
        new("src/GanttCreator.Office/ExcelGanttRowInserter.cs", "Insert"),
        new("src/GanttCreator.Office/ExcelTypeOptionsMaterialiser.cs", "Materialise"),
        new("src/GanttCreator.Office/ExcelConfigRepairer.cs", "Repair"),
        new("src/GanttCreator.Office/ExcelConfigSheetVisibilityRepairer.cs", "Repair"),
        new("src/GanttCreator.Office/ExcelPlotAnchorRepairer.cs", "Repair"),
        new("src/GanttCreator.Office/ExcelGanttRowIdentityRepairer.cs", "Repair"),
        new("src/GanttCreator.Office/ExcelShapeWriter.cs", "Create"),
        // R4.7D: the two workspace-geometry writers. Both mutate the user's
        // VISIBLE worksheet -- a row height and an outline level are user-facing
        // data, not generated content -- so both are data mutations under
        // ADR-0008 D4 and must consult the guard before their first write. The
        // outline writer is listed at "Apply", its first mutating member, so the
        // guard is reached before any outline-level write.
        new("src/GanttCreator.Office/ExcelRowHeightNormaliser.cs", "Normalise"),
        new("src/GanttCreator.Office/ExcelOutlineGroupWriter.cs", "Apply"),
        // R4.7F: the Duration writer mutates the user's VISIBLE worksheet -- the
        // engine-owned Duration column is user-facing table data, not generated
        // content -- so it is a data mutation under ADR-0008 D4 and consults the
        // guard before its single ranged write.
        new("src/GanttCreator.Office/ExcelDurationWriter.cs", "Write"),
        // R4.7F/R4.8A: the StyleKey writer mutates the user's VISIBLE worksheet --
        // the engine-owned StyleKey column is user-facing table data, not generated
        // content -- so it is a data mutation under ADR-0008 D4 and consults the
        // guard before its single ranged write. Listed at "Write".
        new("src/GanttCreator.Office/ExcelStyleKeyWriter.cs", "Write"),
        // R5.11 type-change healing: the normaliser rewrites engine-hidden cells on
        // the user's VISIBLE worksheet when a row's Type changes (StyleKey, label
        // positions, colours, ParentId, lane/stack, sibling order), so it is a data
        // mutation under ADR-0008 D4. Listed at "Normalise", its single entry point,
        // which queries the target guard before any workbook or table access.
        new("src/GanttCreator.Office/ExcelTypeChangeNormaliser.cs", "Normalise"),
        // R4.8A D2: the column-classification restorer hides and locks columns on the
        // user's VISIBLE worksheet, so it mutates user-facing presentation state and
        // consults the guard before its first write. Listed at "EnsureClassification",
        // its first mutating member. It also reads the same code-owned GanttTableSchema
        // as the initialiser, so the classification has one authority.
        new("src/GanttCreator.Office/ExcelColumnPresentationRestorer.cs", "EnsureClassification"),
        // R5.3 D2: the parent/child mutator rewrites the user's VISIBLE table -- a
        // promote rotates a sibling run and clears the moved row's ParentId, a demote
        // assigns a ParentId and a SiblingOrder, a move rotates a sibling window, and
        // a remove re-homes the deleted row's children and deletes the row -- so it is
        // a data mutation under ADR-0008 D4. Listed at "Mutate", the shared entry that
        // Promote, Demote, Move and Remove delegate to, so the guard is reached before
        // any ranged write.
        new("src/GanttCreator.Office/ExcelParentChildMutator.cs", "Mutate"),
        // R5.5: the label-position mutator writes the user's VISIBLE table -- exactly
        // one LabelPosition cell on one body row (bespoke per entity, never
        // group-applied) -- so it is a data mutation under ADR-0008 D4. Listed at
        // "SetLabelPosition", the entry point that consults the shared guard before
        // any workbook or table access.
        new("src/GanttCreator.Office/ExcelLabelPositionMutator.cs", "SetLabelPosition"),
        // R5.14: the date-label mutator writes the user's VISIBLE table --
        // exactly one DateLabelPosition cell on one body row (bespoke per
        // entity, never group-applied) -- so it is a data mutation under
        // ADR-0008 D4. Listed at "SetDateLabelPosition", the entry point
        // that consults the shared guard before any workbook or table access.
        new("src/GanttCreator.Office/ExcelDateLabelPositionMutator.cs", "SetDateLabelPosition"),
        // Owner ruling 2026-10-14: the positionable date label added a
        // SECOND mutating entry point to the same adapter (a delineator's
        // corner write). Both entry points carry their own guard query as
        // their first statement, so both are registered here — the
        // discovery rule works per file, but the order rule works per
        // entry point, and an unregistered entry point could silently
        // drop the guard.
        new("src/GanttCreator.Office/ExcelDateLabelPositionMutator.cs", "SetDateLabelPlacement"),
        // R5.6a: the style-key mutator writes the user's VISIBLE table -- exactly
        // one StyleKey cell on one body row (bespoke per entity, never
        // group-applied) -- so it is a data mutation under ADR-0008 D4. Listed
        // at "SetStyleKey", the entry point that consults the shared guard
        // before any workbook or table access.
        new("src/GanttCreator.Office/ExcelStyleKeyMutator.cs", "SetStyleKey"),
        // R5.8: validation fills change visible worksheet formatting. Each public
        // mutation path checks protection before resolving the workbook/table.
        new("src/GanttCreator.Office/ExcelRowWarningHighlighter.cs", "HighlightRow"),
        new("src/GanttCreator.Office/ExcelRowWarningHighlighter.cs", "HighlightCell"),
        new("src/GanttCreator.Office/ExcelRowWarningHighlighter.cs", "ClearHighlight"),
        new("src/GanttCreator.Office/ExcelRowWarningHighlighter.cs", "ReconcileHighlights"),
        // R5.18h: the column-visibility port hides and unhides the five authoring
        // columns the ribbon's dropdown offers, which is user-visible worksheet
        // state, so it is a data mutation under ADR-0008 D4. Listed at "Apply",
        // the only mutating member; it queries the target guard after resolving
        // the workbook and table and before the first flag write, because the
        // refusal must precede any mutation rather than interrupt it.
        new("src/GanttCreator.Office/ExcelColumnVisibilityPort.cs", "Apply"),
        // R6.4: the grouping adapter creates, stamps, and ungroups shape groups on the
        // user's VISIBLE worksheet - generated content, so a data mutation under
        // ADR-0008 D4 (the `.Locked` assignment in ApplyGroupStamp is the discovered
        // shape). Both mutating entry points carry their own guard query as their first
        // host check - the discovery rule works per file, the order rule per entry
        // point - and ResolveShapes repeats it against the resolved target.
        new("src/GanttCreator.Office/ExcelShapeGrouper.cs", "GroupStaged"),
        new("src/GanttCreator.Office/ExcelShapeGrouper.cs", "UngroupStaged"),
        // R11.3e: the duplicate adapter copies a chart sheet, renames the copied table and writes
        // the new sheet-scoped ChartId. Creating a sheet is a workbook-structure mutation under
        // ADR-0008 D4, so Duplicate queries the shared guard before its first host access. The
        // probe measured that a protected sheet copies, so the refusal here is the user's lock
        // being respected rather than a host limitation.
        new("src/GanttCreator.Office/ExcelChartSheetDuplicator.cs", "Duplicate"),
        new("src/GanttCreator.Office/ExcelGanttChartIdentityRepairer.cs", "Repair"),
        new("src/GanttCreator.Office/ExcelOrphanChartSettingsPruner.cs", "Prune"),
        // R2.11f: the undo adapter deletes the recorded rows from the user's VISIBLE table
        // in one worksheet-row delete, so it is a data mutation under ADR-0008 D4. Listed at
        // "RemoveRows", whose first host check is the shared guard's Query/QueryTarget before
        // any workbook, table or range access.
        new("src/GanttCreator.Office/ExcelRowBatchDeleter.cs", "RemoveRows"),
    ];

    /// <summary>
    /// Mutating Office files that must <em>not</em> consult the guard before their first
    /// mutation, with the reason each one is exempt.
    /// </summary>
    /// <remarks>
    /// <para>
    /// This is a declared exception list, not an oversight list. ADR-0008 D4 requires every
    /// mutating adapter to consult protection before it writes, and the check for that runs in
    /// <see cref="ProtectionOrderViolations"/> over <see cref="MutatingAdapters"/>. A file named
    /// here still has to be discovered as a mutator (its mutation shape is in
    /// <see cref="DataMutationPatterns"/>) — it simply cannot satisfy the ordering rule.
    /// </para>
    /// <para>
    /// ADR-0055's protection adapter is the only member. Its job is to apply and remove the
    /// worksheet protection the guard reads: re-applying <c>UserInterfaceOnly</c> after a reopen
    /// is possible only on an already-protected sheet, and the guard refuses a protected sheet by
    /// design, so asking the guard first would make the recovery path unreachable. The policy that
    /// keeps this safe lives one layer up — the orchestrator decides when to arm, and it only ever
    /// arms the sheet the add-in itself owns.
    /// </para>
    /// </remarks>
    private static readonly string[] ProtectionControlAdapters =
    [
        "src/GanttCreator.Office/ExcelWorksheetProtectionPort.cs",
        // ADR-0055: the arming policy. Same declared exception and the same reason: the guard
        // refuses a protected worksheet, and releasing then re-applying protection is the recovery
        // path for exactly that state (a sheet protected in an earlier session, without the
        // UserInterfaceOnly that does not survive a reopen). A guard-first rule would make the
        // recovery unreachable. It touches COM only through IWorksheetProtectionPort and
        // IShapeWritePort, so the policy itself is contract-tested without a host.
        "src/GanttCreator.Office/WorksheetProtectionArming.cs",
        // ADR-0055: the release window. The same exception again, and unavoidably so: it releases
        // the sheet precisely because the sheet is protected, then re-applies protection afterwards.
        // Its whole job is the state the guard refuses, and it holds no COM of its own - it talks to
        // IWorksheetProtectionPort only.
        "src/GanttCreator.Office/WorksheetProtectionWindow.cs",
        // R5.26: the open-time reconcile is policy over that window. It owns no protection mutation
        // of its own after review F2 delegated the cycle to WorksheetProtectionWindow, so it is
        // classified with the no-mutation sources rather than kept here for a shape it no longer has.
    ];

    /// <summary>
    /// Mutating adapters that still use their own read-only protection probes
    /// (<c>ProtectContents</c>/<c>ProtectStructure</c>) rather than the shared
    /// guard port. ADR-0008 D4 wants the port; this declared set is the
    /// documented debt and must shrink to empty before the R5.8 live
    /// destructive run. Moving a file to the port means deleting it here — the
    /// test fails until the declaration is updated, so the ratchet only
    /// tightens deliberately.
    /// </summary>
    private static readonly string[] PendingGuardPortAdoption = [];

    /// <summary>
    /// The remaining Office sources: ports, outcome types, readers, and the
    /// application-state adapter. An unlisted file fails the classification rule.
    /// </summary>
    private static readonly string[] NoDataMutationOfficeFiles =
    [
        // The port for the column-classification restorer. It declares no mutation of
        // its own; the mutating implementation is registered in MutatingAdapters above.
        "src/GanttCreator.Office/IColumnPresentationPort.cs",
        // R5.18h: the column-visibility port's interface and outcome types. A
        // declaration plus two records -- no interop proxy, no statement, nothing to
        // guard. Its implementation is registered in MutatingAdapters above.
        "src/GanttCreator.Office/IColumnVisibilityPort.cs",
        "src/GanttCreator.Office/ExcelApplicationAdapter.cs",
        "src/GanttCreator.Office/ExcelSheetChangeAnalyzer.cs",
        "src/GanttCreator.Office/ExcelConfigCatalogueReader.cs",
        "src/GanttCreator.Office/ExcelConfigIntegrityChecker.cs",
        // The repair scope composes WorksheetProtectionWindow over the visible Gantt sheet and
        // the configuration sheet. It mutates no data: it releases protection before the Fix
        // sequence and restores it afterwards, so there is no mutation for a guard-first rule to
        // precede.
        "src/GanttCreator.Office/WorkbookRepairProtectionScope.cs",
        // R5.26: the open-time reconcile is policy over WorksheetProtectionWindow (review F2). It
        // owns no COM and no protection call of its own; the window is the declared protection-control
        // adapter that actually releases and re-applies the sheet.
        "src/GanttCreator.Office/WorksheetProtectionReconciler.cs",
        "src/GanttCreator.Office/ExcelGanttTableReader.cs",
        // Refactor Phase 3: the shared single-cell write path. It holds no COM proxy
        // and performs no direct mutation of its own: every read and write goes through
        // the calling adapter's seams, and that adapter's entry point owns the guard.
        "src/GanttCreator.Office/ExcelSingleCellWriter.cs",
        // Refactor Phase 4: the shape appearance collaborator. It holds no COM proxy
        // and touches no host member: every style and text write goes through the
        // ExcelShapeWriter host surface, whose entry point owns the guard.
        "src/GanttCreator.Office/ShapeAppearanceWriter.cs",
        // Refactor Phase 4: the shape-write batch state. It stores the proxies the writer
        // resolved and the timings it measured; it calls the host only through the two
        // shape seams the writer passes in, and that writer's entry points own the guard.
        "src/GanttCreator.Office/ShapeWriteBatch.cs",
        // Refactor Phase 5: the refresh pipeline's dependency and options records.
        // Two declarations plus required-port validation; no COM proxy, no
        // worksheet mutation, nothing for a protection guard to authorise.
        "src/GanttCreator.Office/GanttRefreshDependencies.cs",
        // Refactor Phase 2: the shared table locator. It walks sheets and tables and
        // releases the proxies it skips, but performs no data mutation and consults no
        // protection guard. Every mutating derived adapter keeps its own entry-point
        // guard. Release policy: D1 in plans/office-refactor-plan.md.
        "src/GanttCreator.Office/ExcelTableAdapterBase.cs",
        // ADR-0078 D4: the chart locator. It enumerates sheets, their tables and their
        // sheet-scoped names, releasing every proxy it acquires, but it writes nothing and
        // consults no guard: its callers are the mutating adapters, and each keeps its own
        // entry-point guard. Its rules live in Core (GanttChartResolution), which is
        // Office-free.
        "src/GanttCreator.Office/ExcelGanttChartLocator.cs",
        "src/GanttCreator.Office/IGanttChartLocator.cs",
        "src/GanttCreator.Office/ExcelValue2Matrix.cs",
        // R5.13: the shared body projection. It is pure -- it reads the raw
        // cell matrix the adapters already bulk-read and projects it into the
        // neutral GanttEvent list the Core hierarchy and outline planners
        // consume; it writes nothing and touches no COM object, so it is
        // read-only and consults no guard.
        "src/GanttCreator.Office/ExcelGanttRowProjection.cs",
        // The session's two protection toggles (owner ruling 2026-11-09): two booleans the
        // ribbon writes, and that ExcelWorksheetProtectionPort and the refresh scheduler read.
        // No COM object, no workbook state, and no guard to consult — it changes nothing until
        // a protect runs.
        "src/GanttCreator.Office/ProtectionPreferences.cs",
        // R5.20: the automatic-refresh switch, the same shape as the protection pair — one
        // boolean the ribbon writes and the refresh scheduler reads. It holds no COM proxy and
        // performs no workbook write itself: persisting the row is delegated to the registered
        // IConfigCatalogueWriter, which consults the guard, so there is nothing here to guard.
        "src/GanttCreator.Office/AutoRefreshPreferences.cs",
        // R8.8: the PNG-export preference cache is a session snapshot of two settings rows;
        // the writes go through IConfigCatalogueWriter, which consults the guard.
        "src/GanttCreator.Office/PngExportPreferences.cs",
        "src/GanttCreator.Office/ExcelWorksheetProtectionGuard.cs",
        "src/GanttCreator.Office/GanttRowInsertOutcome.cs",
        "src/GanttCreator.Office/IDurationWritePort.cs",
        "src/GanttCreator.Office/IShapeWritePort.cs",
        "src/GanttCreator.Office/IPanelGridMeasurementPort.cs",
        "src/GanttCreator.Office/ShapeWriteOutcome.cs",
        // R6.2: the staging ownership scheme and its tag builder. Both are pure -- a name
        // prefix and a SHA-256-derived tag computed from the shape name. No interop proxy,
        // no workbook state, and nothing for a protection guard to authorise.
        "src/GanttCreator.Office/ShapeOwnershipScheme.cs",
        "src/GanttCreator.Office/ShapeStagingTag.cs",
        // R6.4: the grouping port's declaration and its read-back record. A declaration
        // plus a record -- no interop proxy, no statement, nothing to guard. Its mutating
        // implementation is registered above.
        "src/GanttCreator.Office/IShapeGroupingPort.cs",
        // R6.4: the grouping stage. Like the staging composer and the reconciler it holds
        // no COM proxy and performs no direct mutation: every group and ungroup goes
        // through the injected IShapeGroupingPort, whose registered mutating
        // implementation performs the guard-first ordering. A guard read here would be
        // unreachable code rather than a missing guard.
        "src/GanttCreator.Office/StagedShapeGrouper.cs",
        // R6.2: the panel staging composer. It holds no COM proxy and issues no direct
        // worksheet mutation: every create and delete goes through the injected
        // IShapeWritePort, whose registered mutating implementation (ExcelShapeWriter)
        // performs the guard-first ordering. Classifying it read-only here is the accurate
        // statement that this file itself has nothing to guard.
        "src/GanttCreator.Office/EditablePanelStagingComposer.cs",
        // R6.5: the staging lifecycle. Like the composer and the grouper it holds no COM
        // proxy and performs no direct mutation: compose, group, delete and the copy seam
        // all go through the injected ports, whose registered mutating implementations
        // perform the guard-first ordering. A guard read here would be unreachable code
        // rather than a missing guard.
        "src/GanttCreator.Office/StagingLifecycle.cs",
        // R6.6: the shared staging-adapter base. It resolves the worksheet carrying
        // tblGanttData and proves staging ownership, but performs no mutation of its own:
        // every mutation goes through a derived adapter's registered entry point. Its
        // protection reads (Query, QueryTarget) are the consultation the derived adapters'
        // entry points own.
        "src/GanttCreator.Office/StagingShapeAdapter.cs",
        // R6.6: the copy adapter. Shape.Copy writes the clipboard, never the workbook, so
        // the source-shape scan finds no data mutation here; the adapter still queries the
        // guard first, the same declared shape as GanttRefreshOrchestrator (a
        // read-only-classified file that consults protection at its boundary).
        "src/GanttCreator.Office/ExcelShapeCopier.cs",
        // R6.6: the copy port, the clipboard reader port and its two records. Declarations
        // plus records - no interop proxy, no statement, nothing to guard.
        "src/GanttCreator.Office/IShapeCopyPort.cs",
        "src/GanttCreator.Office/IClipboardFormatReader.cs",
        // R6.6: the Win32 clipboard reader. It observes the clipboard (open, enumerate,
        // close) and touches no workbook or COM proxy at all.
        "src/GanttCreator.Office/WindowsClipboardFormatReader.cs",
        // R2.11c: the payload port and its record. Declarations only, no interop proxy and
        // nothing to guard.
        "src/GanttCreator.Office/IClipboardPayloadReader.cs",
        // R2.11c: the CF_HTML header/fragment parser. Pure byte-array work; it names no
        // workbook, worksheet or COM object and writes nothing.
        "src/GanttCreator.Office/ClipboardHtmlPayload.cs",
        // R2.11d: the batch port and its typed outcome. Declarations and records; the
        // implementation is the already-classified ExcelGanttRowInserter.
        "src/GanttCreator.Office/IGanttRowBatchAppender.cs",
        "src/GanttCreator.Office/GanttRowBatchOutcome.cs",
        // R2.11f: the undo port and its typed outcome. Declarations and records; the
        // implementation is registered in MutatingAdapters above.
        "src/GanttCreator.Office/IRowBatchDeleter.cs",
        // R6.6: the verified copy stage. Like the composer and the grouper it holds no COM
        // proxy and performs no direct mutation: the copy goes through the injected
        // IShapeCopyPort, whose registered implementation performs the guard-first
        // ordering.
        "src/GanttCreator.Office/StagedShapeCopier.cs",

        // Reads one worksheet's sheet-scoped chart identity. Writes nothing and touches
        // no COM object beyond the caller's own name enumeration, so it is read-only and
        // consults no guard.
        "src/GanttCreator.Office/ChartIdentityReader.cs",
        // Composes a style record from the code-owned catalogue; writes nothing and
        // touches no COM object, so it is read-only and consults no guard.
        "src/GanttCreator.Office/ExportPanelTheme.cs",
        // R8.7 D4: the shared export-composition rule and the host-free aspect record
        // build requests and resolve bounds in memory; they touch no COM object.
        "src/GanttCreator.Office/ExportComposition.cs",
        "src/GanttCreator.Office/ShapeOwnershipTag.cs",
        "src/GanttCreator.Office/ShapeDeltaCache.cs",
        "src/GanttCreator.Office/ExcelPanelGridMeasurement.cs",
        "src/GanttCreator.Office/ExcelInsertedRowSelector.cs",
        "src/GanttCreator.Office/IInsertedRowSelector.cs",
        "src/GanttCreator.Office/ExcelApplicationStateScope.cs",
        "src/GanttCreator.Office/IGanttRowInserter.cs",
        "src/GanttCreator.Office/GanttTableReadOutcome.cs",
        "src/GanttCreator.Office/GanttValidationReportOutcome.cs",
        "src/GanttCreator.Office/IConfigCatalogueReader.cs",
        "src/GanttCreator.Office/IConfigCatalogueWriter.cs",
        "src/GanttCreator.Office/IWorkbookRecovery.cs",
        "src/GanttCreator.Office/IConfigIntegrityChecker.cs",
        "src/GanttCreator.Office/ExcelConfigSheetInspector.cs",
        "src/GanttCreator.Office/IConfigRepairer.cs",
        "src/GanttCreator.Office/IConfigSheetVisibilityRepairer.cs",
        "src/GanttCreator.Office/IPlotAnchorRepairer.cs",
        // R11.3b: the shared chart-table traversal reads workbook proxies and releases the
        // ones it does not return; it never mutates. The adapters it serves remain
        // registered above, and each still consults the guard before its own first write.
        "src/GanttCreator.Office/GanttChartTableWalk.cs",
        // R11.3b: the one best-effort proxy release. It frees a proxy the caller acquired
        // and does not return; it touches no worksheet content.
        "src/GanttCreator.Office/ComProxyRelease.cs",
        "src/GanttCreator.Office/IGanttRowIdentityRepairer.cs",
        "src/GanttCreator.Office/IExcelApplicationAdapter.cs",
        "src/GanttCreator.Office/ISheetChangeAnalyzer.cs",
        "src/GanttCreator.Office/IGanttTableReader.cs",
        "src/GanttCreator.Office/IGanttValidationReporter.cs",
        "src/GanttCreator.Office/IRowWarningHighlighter.cs",
        "src/GanttCreator.Office/InternalsVisibleTo.cs",
        "src/GanttCreator.Office/ITypeOptionsMaterialiser.cs",
        "src/GanttCreator.Office/IWorkbookInitialiser.cs",
        "src/GanttCreator.Office/IWorksheetProtectionGuard.cs",
        "src/GanttCreator.Office/ProtectionGuardOutcome.cs",
        "src/GanttCreator.Office/ValidationReportComposer.cs",
        "src/GanttCreator.Office/WorkbookInitialiseOutcome.cs",
        // R5.3 D2: the parent/child mutation port and its outcome. The port declares
        // Promote/Demote and the typed outcome; it performs no mutation of its own --
        // the mutating implementation is registered in MutatingAdapters above.
        "src/GanttCreator.Office/IParentChildMutator.cs",
        // R5.5: the label-position port and the selection identifier. The port declares
        // the single write and its typed outcome -- the mutating implementation is
        // registered in MutatingAdapters above. The identifier reads the active cell
        // against the table and pushes the native SheetSelectionChange event; it
        // mutates no workbook content, so a guard consultation would be unreachable
        // code rather than a missing guard.
        "src/GanttCreator.Office/ILabelPositionMutator.cs",
        // R5.6a: the style-key port. The port declares the single
        // write and its typed outcome -- the mutating implementation is
        // registered in MutatingAdapters above.
        "src/GanttCreator.Office/IStyleKeyMutator.cs",
        // R5.14: the date-label port. The port declares the single
        // write and its typed outcome -- the mutating implementation is
        // registered in MutatingAdapters above.
        "src/GanttCreator.Office/IDateLabelPositionMutator.cs",
        "src/GanttCreator.Office/ISelectionIdentifier.cs",
        "src/GanttCreator.Office/ExcelSelectionIdentifier.cs",
        // R4.3: the origin translation and the scene-to-request renderer. Both
        // are pure functions over already-resolved Core values - neither holds a
        // COM proxy, names an interop type, or mutates anything - so a protection
        // consultation would be unreachable code rather than a missing guard.
        "src/GanttCreator.Office/ChartOriginDelta.cs",
        "src/GanttCreator.Office/SceneShapeRenderer.cs",
        // R4.6: the style-token-to-property mapper. Like the renderer it is a
        // pure function over already-resolved Core values - it reads no COM
        // proxy, names no interop type, and mutates nothing - so a protection
        // consultation would be unreachable code rather than a missing guard.
        // The interop surface is confined to ExcelShapeWriter.ApplyStyle.
        "src/GanttCreator.Office/OfficeStyleMapper.cs",
        // R4.7: the reconciliation plan and its executor. Like the renderer and
        // the mapper these are pure logic over already-resolved Core values - the
        // planner touches nothing but two lists, and the executor holds no COM
        // proxy and names no interop type. The protection consultation belongs to
        // the adapter each call reaches (ExcelShapeWriter.Create/Update/Delete),
        // so a guard read here would be unreachable code rather than a missing
        // guard. The reconciler is deliberately not a mutating adapter in this
        // classification for the same reason.
        "src/GanttCreator.Office/ShapeReconcilePlan.cs",
        "src/GanttCreator.Office/ShapeReconciler.cs",
        // R4.7D: the two workspace-geometry ports. These are interface
        // declarations only -- no interop proxy, no statement, nothing to guard.
        // Their implementations are the two mutating adapters registered above.
        "src/GanttCreator.Office/IRowHeightNormalisationPort.cs",
        "src/GanttCreator.Office/IOutlineGroupPort.cs",
        // R4.8A: the scene-request factory and its port. The factory is a pure
        // function over events, a settings map, a registry, and a measured grid - it
        // reads no COM proxy, names no interop type, and mutates nothing - so a
        // protection consultation would be unreachable code rather than a missing
        // guard. The protection question for the refresh it feeds is asked by the
        // orchestrator below, before any write, which is where it belongs: a
        // read-only collaborator cannot know whether the refresh as a whole may
        // proceed.
        "src/GanttCreator.Office/ISceneBuildRequestFactory.cs",
        "src/GanttCreator.Office/ExcelSceneBuildRequestFactory.cs",
        // Plan §13.2: the three chart-bound wrappers. Each is pure delegation over an
        // already-constructed port - no COM proxy, no interop type, no statement that mutates
        // anything - so a protection consultation here would be unreachable code rather than a
        // missing guard. The protection question belongs to the pass (GanttRefreshOrchestrator)
        // and to the adapters that actually write.
        "src/GanttCreator.Office/ChartScopedPorts.cs",
        // R4.8A: the orchestrator's port and outcome. A pure interface declaration
        // with no statement and nothing to guard.
        "src/GanttCreator.Office/IGanttRefreshOrchestrator.cs",
        // R4.8A: the refresh orchestrator. It DOES drive a refresh that mutates the
        // visible worksheet, so it is listed here for a precise reason rather than
        // because it is inert: it holds no COM proxy and performs no direct mutation
        // itself - every write is delegated to a registered mutating adapter, each of
        // which consults the guard. Classifying it as a mutating adapter is
        // impossible, and trying produced a clear "no mutation shape was found in it"
        // failure, which is this registry working correctly. What the orchestrator
        // DOES do is consult the guard itself, before the first write, so a protected
        // sheet is refused once at the boundary rather than being discovered halfway
        // through - and that behaviour is pinned by
        // GanttRefreshOrchestratorTests.The_protection_guard_is_consulted_before_any_write.
        "src/GanttCreator.Office/GanttRefreshOrchestrator.cs",
        // R4.8A D8: the application-state scope port. An interface declaration plus
        // its no-op implementation - no COM proxy, no statement that mutates
        // anything, and no host call. The SETTING it manipulates is restored, not
        // changed on the user's behalf: the scope exists precisely so a command
        // cannot leave a setting altered, which is the opposite of a data mutation
        // and therefore not a guard candidate.
        "src/GanttCreator.Office/IApplicationStateScope.cs",
        // R4.7F/R4.8A: a pure interface declaration with no statement and nothing
        // to guard; its implementation consults the shared guard and is registered
        // above as a mutating adapter.
        "src/GanttCreator.Office/IStyleKeyWritePort.cs",
        // ADR-0055: the worksheet-protection port's interface. A declaration plus two
        // outcome types - no interop proxy, no statement, nothing to guard. Its
        // implementation is the one declared protection-control adapter, which cannot
        // consult the guard for the reason recorded on ProtectionControlAdapters.
        "src/GanttCreator.Office/IWorksheetProtectionPort.cs",
        // R5.26: the reconciler's narrow interface. One declaration, no interop proxy, no statement,
        // nothing to guard. Its implementation is declared in ProtectionControlAdapters above.
        "src/GanttCreator.Office/IWorksheetProtectionReconciler.cs",
        // ADR-0055: the protection-ownership fact the guard reads. An interface plus a
        // single volatile boolean - no interop proxy, no host call, and nothing to
        // guard. It exists precisely so the ownership decision costs the refresh no
        // round trip, which is why it must stay a plain in-memory flag.
        "src/GanttCreator.Office/ProtectionOwnershipSource.cs",
        // ADR-0055: the arming memory beside it. Same reasoning - one volatile boolean
        // and no interop type - and it must stay that way: arming is a session fact, and
        // a host call here would be the per-refresh round trip the design forbids.
        "src/GanttCreator.Office/ProtectionArmingState.cs",
        // R7.1: the PowerPoint fact port, its records and its two helpers. None of them
        // touches the worksheet: the port is a declaration only, the snapshot reads
        // process facts, the tracker releases proxies, and the adapter reads
        // presentation/window/view/slide facts. A protection consultation here would be
        // unreachable code -- the worksheet-protection question belongs to whoever writes
        // to the workbook, and Phase 7 never writes to it. The adapter's one host call is
        // a read; its ownership rule is pinned by PowerPointProxyOwnershipTests.
        "src/GanttCreator.Office/IPowerPointApplicationPort.cs",
        "src/GanttCreator.Office/PowerPointProcessSnapshot.cs",
        "src/GanttCreator.Office/PowerPointProxyOwnership.cs",
        "src/GanttCreator.Office/PowerPointTransferAdapter.cs",
        // R7.2: the target fact gatherer drives the port and calls the Core table; it writes
        // nothing, holds no proxy, and consults no guard.
        "src/GanttCreator.Office/PowerPointTargetResolver.cs",
        // R7.3: the paste port is a declaration whose observation names no interop type; the
        // stage drives the port and calls the Core validator. Neither touches the workbook --
        // a paste mutates a PowerPoint slide, not the visible worksheet -- so a protection
        // consultation here would be unreachable code. The refusal leaves the worksheet
        // untouched; R7.5 owns the transfer failure policy.
        "src/GanttCreator.Office/IPowerPointPastePort.cs",
        "src/GanttCreator.Office/PowerPointPasteStage.cs",
        // R7.5: the transfer-failure taxonomy, the measured retry policy and its bounded loop,
        // the mapper and the paste-residue cleanup. None touches the Excel worksheet -- the
        // taxonomy and mapper are pure, the retry loop carries no host call, and the cleanup
        // deletes a PowerPoint slide shape -- so a protection consultation here would be
        // unreachable code, the same statement the R7.1-R7.4 entries make.
        "src/GanttCreator.Office/PowerPointTransferFailure.cs",
        "src/GanttCreator.Office/PowerPointTransientRetryPolicy.cs",
        "src/GanttCreator.Office/PowerPointRetryLoop.cs",
        "src/GanttCreator.Office/PowerPointTransferFailureMapper.cs",
        "src/GanttCreator.Office/PowerPointPasteResidueCleanup.cs",
        // R11.3e: the chart-sheet duplicate port and its two outcome types. A declaration plus pure
        // records - no interop proxy, no statement, nothing to guard. Its implementation is
        // registered above as a mutating adapter.
        "src/GanttCreator.Office/IChartSheetDuplicator.cs",
        "src/GanttCreator.Office/IGanttChartIdentityRepairer.cs",
        "src/GanttCreator.Office/IOrphanChartSettingsPruner.cs",
    ];

    /// <summary>
    /// The shared guard port's type name. A registered adapter either mentions
    /// it (adopted) or is declared in
    /// <see cref="PendingGuardPortAdoption"/> (documented debt).
    /// </summary>
    private const string GuardPortTypeName = "IWorksheetProtectionGuard";

    /// <summary>The evidence ledger that must name every pending-adoption file.</summary>
    private const string LedgerRelativePath = "docs/KNOWN-LIMITATIONS.md";

    private const string OfficeSourceDirectory = "src/GanttCreator.Office";

    /// <summary>
    /// Literal data-mutation shapes. <c>Value2 =</c> is matched as an
    /// assignment (a following <c>=</c> makes it a comparison, not a
    /// mutation); the rest are creation calls the adapters issue against COM
    /// collections.
    /// </summary>
    private static readonly string[] DataMutationPatterns =
    [
        "ListObjects.Add(",
        "listObjects.Add(",
        "ListRows.Add(",
        "listRows.Add(",
        "ListColumns.Add(",
        "listColumns.Add(",
        "Sheets.Add(",
        "sheets.Add(",
        "Names.Add(",
        "names.Add(",
        // R11.3e: deleting a defined name removes workbook state as surely as adding one. The
        // pattern is the member call, so `definedName.Delete()` matches it and a shape's Delete does
        // not.
        "Name.Delete(",
        // R2.11f: deleting a worksheet row removes user-visible table data as surely as writing
        // it. `Delete(Type.Missing)` is the row-range delete shape (a `ListRow.Delete()` or a
        // shape delete carries no argument), and the only two producers are the already-
        // classified ExcelGanttRowInserter and the ExcelRowBatchDeleter registered above.
        ".Delete(Type.Missing)",
        "_catalogueWriter.Write(",
        // ADR-0055: applying and removing worksheet protection changes workbook state just as
        // surely as a cell write, so the discovery rule must see it. Adding the shape here is
        // what forces the two protection files to be classified deliberately.
        ".Protect(",
        ".Unprotect(",
        "AddComment(",
        "Comment.Text(",
        "comment.Text(",
        "Comment.Delete(",
        "comment.Delete(",
        ".Visible=",
        // R4.1: the live shape writer. A shape is generated content on the
        // user's visible worksheet, so creating one is a data mutation under
        // ADR-0008 D4 and must consult the protection guard first. Without these
        // three patterns the writer would have been auto-classified read-only and
        // would have escaped the guard ordering silently.
        "Shapes.AddShape(",
        "shapes.AddShape(",
        "Shapes.AddLine(",
        "shapes.AddLine(",
        "Shapes.AddTextbox(",
        "shapes.AddTextbox(",
        "Shapes.BuildFreeform(",
        "shapes.BuildFreeform(",
    ];

    /// <summary>
    /// Members that are mutations only when ASSIGNED. A following <c>=</c> makes the
    /// occurrence a comparison, not a write, so these are matched through
    /// <see cref="ContainsAssignment"/> rather than as plain substrings.
    /// </summary>
    /// <remarks>
    /// <para>
    /// R4.7D's worksheet geometry writers: <c>RowHeight</c> and <c>OutlineLevel</c> are
    /// user-visible worksheet data, not generated content, so writing either is a data
    /// mutation under ADR-0008 D4.
    /// </para>
    /// <para>
    /// <c>.Value2</c> has always been matched this way. The R4.7D worksheet geometry
    /// members <c>.RowHeight</c> and <c>.OutlineLevel</c> were previously plain
    /// substrings (<c>".RowHeight="</c>), which a COMPARISON also contains:
    /// <c>row.RowHeight == expected</c> contains <c>".RowHeight="</c> at the first
    /// <c>=</c>, so a file that only ever COMPARED a row height was classified as a
    /// mutating adapter and made to carry guard-first ordering it did not need -- and,
    /// worse, a registered adapter whose only "mutation" was a comparison satisfied the
    /// discovery rule for the wrong reason. All three now get the same treatment.
    /// </para>
    /// </remarks>
    private static readonly string[] AssignedMutationMembers =
    [
        ".Value2",
        ".RowHeight",
        ".OutlineLevel",
        // R4.8A D2: the managed columns' presentation state. `.Locked` sets the
        // stored cell format and `.Hidden` hides the worksheet column, so both are
        // user-visible worksheet state and a data mutation under ADR-0008 D4 --
        // without them the column-classification restorer would have been
        // auto-classified read-only and would have escaped guard-first ordering
        // silently, which is exactly what the R4.1 note on Shapes.AddShape records
        // happening once already.
        //
        // Both go through ContainsAssignment rather than being plain substrings,
        // because the adapter COMPARES both before writing (`if (ReadHiddenFlag(...) !=
        // wanted)`), and a comparison contains the same text as a write.
        ".Locked",
        ".Hidden",
        ".Color",
        ".ColorIndex",
    ];

    /// <summary>
    /// Substrings that mark a read-only protection consultation: the
    /// initialiser's probe seams, the PIA probe properties, and the shared
    /// guard port's single method call. Matched on token text with string
    /// literals blanked, so neither a comment nor a message string can satisfy
    /// the rule, and a refusal-reason name such as <c>TargetProtected</c>
    /// cannot either.
    /// </summary>
    private static readonly string[] ProtectionReadPatterns =
    [
        "IsWorksheetProtected",
        "IsWorkbookStructureProtected",
        "ProtectContents",
        "ProtectStructure",
        ".Query(",
        "QueryTarget(",
        // R6.6: the shared staging-adapter base owns the guard query. A mutating derived
        // adapter calls this seam as its first host check, so the source-shape scan must
        // recognise it as the consultation it is. The base is classified read-only, so its
        // own Query/QueryTarget reads are not what satisfies the derived file's rule.
        "CheckEntryGuard(",
    ];

    [Fact]
    public void Every_office_source_file_is_classified()
    {
        var sources = ReadOfficeSources();

        var violations = ClassificationViolations(
            sources,
            MutatingAdapters.Select(adapter => adapter.RelativePath)
                .Concat(ProtectionControlAdapters)
                .ToArray(),
            NoDataMutationOfficeFiles);

        Assert.True(
            violations.Count == 0,
            "Unclassified Office source files: " + string.Join(" | ", violations));
    }

    [Fact]
    public void Data_mutation_discovery_matches_the_registered_adapters()
    {
        var sources = ReadOfficeSources();

        var violations = DiscoveryViolations(
            sources,
            MutatingAdapters.Select(adapter => adapter.RelativePath)
                .Concat(ProtectionControlAdapters)
                .ToArray());

        Assert.True(
            violations.Count == 0,
            "Mutating-adapter registry drift: " + string.Join(" | ", violations));
    }

    [Fact]
    public void Registered_mutating_adapters_consult_protection_before_their_first_mutation()
    {
        var sources = ReadOfficeSources();

        var violations = ProtectionOrderViolations(sources, MutatingAdapters);

        Assert.True(
            violations.Count == 0,
            "Protection-order violations: " + string.Join(" | ", violations));
    }

    [Fact]
    public void Guard_port_pending_adoption_is_the_declared_and_documented_set()
    {
        var sources = ReadOfficeSources();

        var inlineOnly = MutatingAdapters
            .Select(adapter => adapter.RelativePath)
            .Where(path => !sources[path].Contains(GuardPortTypeName, StringComparison.Ordinal))
            .Order(StringComparer.Ordinal)
            .ToArray();
        var declared = PendingGuardPortAdoption.Order(StringComparer.Ordinal).ToArray();

        Assert.Equal(declared, inlineOnly);

        // Every declared file must be named in the ledger, so the debt cannot
        // exist only inside this test.
        var ledger = File.ReadAllText(LocateRepoFile(LedgerRelativePath));
        var undocumented = declared
            .Where(path => !ledger.Contains(Path.GetFileName(path), StringComparison.Ordinal))
            .ToArray();

        Assert.True(
            undocumented.Length == 0,
            "Pending guard-port adoption is not recorded in " + LedgerRelativePath + ": " +
                string.Join(", ", undocumented));
    }

    // ---- Positive controls (AGENTS.md: every validator ships with one) ----

    [Fact]
    public void Checker_flags_a_mutation_that_precedes_the_protection_read()
    {
        const string MutationFirst = """
            class Adapter
            {
                void Write()
                {
                    sheet.Range["A1"].Value2 = values;
                    if (config.ProtectContents)
                    {
                        return;
                    }
                }
            }
            """;

        var violations = ProtectionOrderViolations(
            Sources(("src/GanttCreator.Office/Adapter.cs", MutationFirst)),
            [new MutatingAdapter("src/GanttCreator.Office/Adapter.cs", "Write")]);

        Assert.NotEmpty(violations);
    }

    [Fact]
    public void Checker_flags_a_mutating_entry_point_with_no_protection_read()
    {
        const string NoProtectionRead = """
            class Adapter
            {
                void Write()
                {
                    sheet.Range["A1"].Value2 = values;
                }
            }
            """;

        var violations = ProtectionOrderViolations(
            Sources(("src/GanttCreator.Office/Adapter.cs", NoProtectionRead)),
            [new MutatingAdapter("src/GanttCreator.Office/Adapter.cs", "Write")]);

        Assert.NotEmpty(violations);
    }

    [Fact]
    public void Checker_accepts_the_guard_port_shape()
    {
        const string GuardPortShape = """
            class Adapter
            {
                private readonly IWorksheetProtectionGuard _guard;

                void Write()
                {
                    if (_guard.Query() != ProtectionGuardOutcome.NotProtected)
                    {
                        return;
                    }

                    sheet.Range["A1"].Value2 = values;
                }
            }
            """;

        var violations = ProtectionOrderViolations(
            Sources(("src/GanttCreator.Office/Adapter.cs", GuardPortShape)),
            [new MutatingAdapter("src/GanttCreator.Office/Adapter.cs", "Write")]);

        Assert.Empty(violations);
    }

    [Fact]
    public void Checker_ignores_comments_and_message_strings()
    {
        // The only protection-looking text is a comment and a string literal;
        // neither may satisfy the rule (and a '==' comparison is not a write).
        const string CommentOnly = """
            class Adapter
            {
                void Write()
                {
                    // ProtectContents is not checked here.
                    sheet.Range["A1"].Value2 = "set ProtectContents first";
                    if (sheet.ProtectContents == true)
                    {
                        return;
                    }
                }
            }
            """;

        var violations = ProtectionOrderViolations(
            Sources(("src/GanttCreator.Office/Adapter.cs", CommentOnly)),
            [new MutatingAdapter("src/GanttCreator.Office/Adapter.cs", "Write")]);

        Assert.NotEmpty(violations);
    }

    [Fact]
    public void Checker_does_not_flag_a_read_only_adapter_file()
    {
        const string MutatingAdapterShape = """
            class Adapter
            {
                void Write()
                {
                    if (IsWorksheetProtected(sheet))
                    {
                        return;
                    }

                    sheet.Range["A1"].Value2 = values;
                }
            }
            """;
        const string ReadOnlyAdapter = """
            class Reader
            {
                object? Read()
                {
                    return sheet.ProtectContents;
                }
            }
            """;

        var registered = new[] { "src/GanttCreator.Office/Adapter.cs" };

        Assert.Empty(DiscoveryViolations(
            Sources(
                ("src/GanttCreator.Office/Adapter.cs", MutatingAdapterShape),
                ("src/GanttCreator.Office/Reader.cs", ReadOnlyAdapter)),
            registered));
        Assert.Empty(ClassificationViolations(
            Sources(
                ("src/GanttCreator.Office/Adapter.cs", MutatingAdapterShape),
                ("src/GanttCreator.Office/Reader.cs", ReadOnlyAdapter)),
            registered,
            ["src/GanttCreator.Office/Reader.cs"]));
    }

    [Fact]
    public void Checker_flags_an_unregistered_mutating_file()
    {
        const string Unregistered = """
            class Inserter
            {
                void Add()
                {
                    table.ListRows.Add();
                }
            }
            """;

        var violations = DiscoveryViolations(
            Sources(
                ("src/GanttCreator.Office/Adapter.cs", "class Adapter { }"),
                ("src/GanttCreator.Office/Inserter.cs", Unregistered)),
            ["src/GanttCreator.Office/Adapter.cs"]);

        Assert.NotEmpty(violations);
    }

    [Fact]
    public void Checker_treats_shape_creation_as_a_data_mutation()
    {
        // Positive control for the four R4.1 shape-creation patterns: a file whose
        // only mutation is AddShape must be discovered as mutating, so the live
        // shape writer cannot be auto-classified read-only and escape the guard
        // ordering.
        const string ShapeWriterShape = """
            class Writer
            {
                void Create()
                {
                    if (IsWorksheetProtected(sheet))
                    {
                        return;
                    }

                    shapes.AddShape(0, 0f, 0f, 10f, 10f);
                }
            }
            """;

        var registered = new[] { "src/GanttCreator.Office/Writer.cs" };

        Assert.Empty(DiscoveryViolations(
            Sources(("src/GanttCreator.Office/Writer.cs", ShapeWriterShape)),
            registered));
        Assert.Empty(ProtectionOrderViolations(
            Sources(("src/GanttCreator.Office/Writer.cs", ShapeWriterShape)),
            [new MutatingAdapter("src/GanttCreator.Office/Writer.cs", "Create")]));
    }

    [Fact]
    public void Checker_flags_a_shape_writer_that_mutates_before_the_guard()
    {
        // The negative of the control above: same patterns, wrong order.
        const string MutationFirst = """
            class Writer
            {
                void Create()
                {
                    shapes.AddShape(0, 0f, 0f, 10f, 10f);
                    if (IsWorksheetProtected(sheet))
                    {
                        return;
                    }
                }
            }
            """;

        Assert.NotEmpty(ProtectionOrderViolations(
            Sources(("src/GanttCreator.Office/Writer.cs", MutationFirst)),
            [new MutatingAdapter("src/GanttCreator.Office/Writer.cs", "Create")]));
    }

    [Fact]
    public void Checker_flags_a_stale_registration()
    {
        // A registered file that no longer mutates anything is drift too: the
        // registry must not claim protection work for a read-only file.
        var violations = DiscoveryViolations(
            Sources(("src/GanttCreator.Office/Adapter.cs", "class Adapter { }")),
            ["src/GanttCreator.Office/Adapter.cs"]);

        Assert.NotEmpty(violations);
    }

    [Fact]
    public void Checker_ignores_an_equality_comparison_of_a_geometry_member()
    {
        // The negative control for the two R4.7D members. `.RowHeight=` and
        // `.OutlineLevel=` were plain substrings, and `==` CONTAINS them -- so a file
        // that only ever compared a row height was discovered as a mutating adapter and
        // made to carry guard-first ordering it had no reason to have. A comparison
        // mutates nothing, so it must classify as read-only.
        const string ComparisonOnly = """
            class Reader
            {
                bool Matches(Range row, double expected)
                {
                    return row.RowHeight == expected;
                }

                bool MatchesLevel(Range row, object level)
                {
                    return row.OutlineLevel == level;
                }
            }
            """;

        var sources = Sources(("src/GanttCreator.Office/Reader.cs", ComparisonOnly));

        Assert.Empty(DiscoveryViolations(sources, []));
        Assert.Empty(ProtectionOrderViolations(sources, []));
    }

    [Fact]
    public void Checker_treats_an_assignment_of_a_geometry_member_as_a_mutation()
    {
        // The positive control for the two rows above: the same members, assigned.
        // Without this, deleting `AssignedMutationMembers` from
        // `ContainsMutationShape` would leave the comparison test green while the two
        // geometry writers were auto-classified read-only and escaped the guard
        // ordering silently -- which is exactly what the original missing patterns
        // would have caused.
        const string AssignsRowHeight = """
            class Adapter
            {
                void Apply()
                {
                    if (IsWorksheetProtected(sheet))
                    {
                        return;
                    }

                    row.RowHeight = 18;
                }
            }
            """;
        const string AssignsOutlineLevel = """
            class Adapter
            {
                void Apply()
                {
                    if (IsWorksheetProtected(sheet))
                    {
                        return;
                    }

                    range.OutlineLevel = 1;
                }
            }
            """;

        foreach (string source in new[] { AssignsRowHeight, AssignsOutlineLevel })
        {
            var sources = Sources(("src/GanttCreator.Office/Adapter.cs", source));
            var registered = new[] { "src/GanttCreator.Office/Adapter.cs" };

            Assert.Empty(
                DiscoveryViolations(sources, registered));
            Assert.Empty(
                ProtectionOrderViolations(sources, [new MutatingAdapter("src/GanttCreator.Office/Adapter.cs", "Apply")]));
        }
    }

    [Fact]
    public void Checker_flags_a_geometry_mutation_that_precedes_the_protection_read()
    {
        // The ordering control for the same two members: an assignment after the guard
        // is fine, the same assignment before it is a violation. This is what proves
        // `FirstMutationIndex` locates the ASSIGNMENT -- if it located the first
        // `.RowHeight=` substring instead, this file's guard read would still be
        // reported as coming first.
        const string MutationFirst = """
            class Adapter
            {
                void Apply()
                {
                    row.RowHeight = 18;
                    if (IsWorksheetProtected(sheet))
                    {
                        return;
                    }
                }
            }
            """;

        Assert.NotEmpty(ProtectionOrderViolations(
            Sources(("src/GanttCreator.Office/Adapter.cs", MutationFirst)),
            [new MutatingAdapter("src/GanttCreator.Office/Adapter.cs", "Apply")]));
    }

    [Fact]
    public void Checker_does_not_report_a_comparison_as_the_mutation_the_order_is_measured_against()
    {
        // The first mutation here is the COMPARISON on line 8; the real assignment is
        // several lines later. If `FirstMutationIndex` matched the comparison, the
        // protection read on line 11 would appear to come AFTER it and this file would
        // be wrongly reported as mutating before its guard.
        const string CompareThenReadThenAssign = """
            class Adapter
            {
                void Apply()
                {
                    if (row.RowHeight == expected)
                    {
                        return;
                    }

                    if (IsWorksheetProtected(sheet))
                    {
                        return;
                    }

                    row.RowHeight = 18;
                }
            }
            """;

        Assert.Empty(ProtectionOrderViolations(
            Sources(("src/GanttCreator.Office/Adapter.cs", CompareThenReadThenAssign)),
            [new MutatingAdapter("src/GanttCreator.Office/Adapter.cs", "Apply")]));
    }

    [Fact]
    public void Checker_reports_an_unclassified_file()
    {
        var violations = ClassificationViolations(
            Sources(
                ("src/GanttCreator.Office/Adapter.cs", "class Adapter { }"),
                ("src/GanttCreator.Office/Newcomer.cs", "class Newcomer { }")),
            ["src/GanttCreator.Office/Adapter.cs"],
            []);

        Assert.NotEmpty(violations);
    }

    // ---- Checker ----

    /// <summary>
    /// Returns one message per mutating-adapter source that is neither
    /// registered nor represented in the declared read-only set.
    /// </summary>
    /// <param name="sources">Repo-relative path → source text.</param>
    /// <param name="registeredPaths">The registered mutating adapters.</param>
    /// <param name="readOnlyPaths">The declared read-only Office sources.</param>
    /// <returns>One message per unclassified file; empty when every file is classified.</returns>
    private static List<string> ClassificationViolations(
        Dictionary<string, string> sources,
        string[] registeredPaths,
        string[] readOnlyPaths)
    {
        var classified = new HashSet<string>(registeredPaths, StringComparer.Ordinal);
        foreach (var path in readOnlyPaths)
        {
            _ = classified.Add(path);
        }

        return sources.Keys
            .Where(path => !classified.Contains(path))
            .Order(StringComparer.Ordinal)
            .Select(path => $"{path} is not classified as a mutating adapter or as read-only.")
            .ToList();
    }

    /// <summary>
    /// Returns one message per discovery mismatch: a file that mutates without
    /// being registered, or a registered file that no longer mutates.
    /// </summary>
    /// <param name="sources">Repo-relative path → source text.</param>
    /// <param name="registeredPaths">The registered mutating adapters.</param>
    /// <returns>One message per mismatch; empty when discovery and registry agree.</returns>
    private static List<string> DiscoveryViolations(
        Dictionary<string, string> sources,
        string[] registeredPaths)
    {
        var discovered = sources
            .Where(pair => ContainsMutationShape(CodeOnly(pair.Value)))
            .Select(pair => pair.Key)
            .Order(StringComparer.Ordinal)
            .ToArray();
        var registered = registeredPaths.Order(StringComparer.Ordinal).ToArray();

        var violations = new List<string>();
        violations.AddRange(discovered
            .Except(registered, StringComparer.Ordinal)
            .Select(path => $"{path} mutates workbook content but is not registered as a mutating adapter."));
        violations.AddRange(registered
            .Except(discovered, StringComparer.Ordinal)
            .Select(path => $"{path} is registered as a mutating adapter but no mutation shape was found in it."));
        return violations;
    }

    /// <summary>
    /// Returns one message per registered adapter whose entry point does not
    /// consult protection, or whose file consults protection only after its
    /// first data mutation.
    /// </summary>
    /// <param name="sources">Repo-relative path → source text.</param>
    /// <param name="adapters">The registered mutating adapters.</param>
    /// <returns>One message per violation; empty when the order rule holds.</returns>
    private static List<string> ProtectionOrderViolations(
        Dictionary<string, string> sources,
        IEnumerable<MutatingAdapter> adapters)
    {
        var violations = new List<string>();

        foreach (var adapter in adapters)
        {
            if (!sources.TryGetValue(adapter.RelativePath, out var source))
            {
                violations.Add($"{adapter.RelativePath} was not found among the Office sources.");
                continue;
            }

            var code = CodeOnly(source);

            if (!ContainsMutationShape(code))
            {
                violations.Add(
                    $"{adapter.RelativePath} is registered as a mutating adapter but no mutation shape was found in it.");
                continue;
            }

            var protectionIndex = FirstPatternIndex(code, ProtectionReadPatterns);
            if (protectionIndex < 0)
            {
                violations.Add(
                    $"{adapter.RelativePath} never consults protection " +
                    "(" + string.Join(", ", ProtectionReadPatterns) + ").");
                continue;
            }

            if (protectionIndex > FirstMutationIndex(code))
            {
                violations.Add(
                    $"{adapter.RelativePath} mutates workbook content before its first protection read.");
            }

            if (!EntryMethodConsultsProtection(source, adapter.EntryMethod))
            {
                violations.Add(
                    $"{adapter.EntryMethod} in {adapter.RelativePath} does not consult protection before it runs.");
            }
        }

        return violations;
    }

    /// <summary>
    /// Returns whether the named method's own tokens include a protection
    /// read, so an adapter cannot keep the check in an unreachable helper.
    /// </summary>
    /// <param name="source">The adapter source text.</param>
    /// <param name="methodName">The entry-point method name.</param>
    /// <returns><see langword="true"/> when the method consults protection.</returns>
    private static bool EntryMethodConsultsProtection(string source, string methodName)
    {
        var method = CSharpSyntaxTree.ParseText(source)
            .GetRoot()
            .DescendantNodes()
            .OfType<MethodDeclarationSyntax>()
            .FirstOrDefault(candidate => string.Equals(
                candidate.Identifier.ValueText,
                methodName,
                StringComparison.Ordinal));

        return method is not null
            && FirstPatternIndex(TokenText(method), ProtectionReadPatterns) >= 0;
    }

    /// <summary>
    /// Returns whether the code contains a data-mutation shape.
    /// </summary>
    /// <param name="code">Token text with comments and string contents removed.</param>
    /// <returns><see langword="true"/> when a mutation shape is present.</returns>
    private static bool ContainsMutationShape(string code) =>
        ContainsAnyAssignment(code)
        || DataMutationPatterns.Any(pattern => code.Contains(pattern, StringComparison.Ordinal));

    /// <summary>
    /// Returns whether any of the assignment-only members is assigned.
    /// </summary>
    /// <param name="code">Token text with comments and string contents removed.</param>
    /// <returns><see langword="true"/> when one is assigned rather than compared.</returns>
    private static bool ContainsAnyAssignment(string code) =>
        AssignedMutationMembers.Any(member => ContainsAssignment(code, member));

    /// <summary>
    /// Returns whether the token text assigns to <paramref name="member"/> (a
    /// following <c>=</c> means the occurrence is a comparison, not a write).
    /// </summary>
    /// <param name="code">Token text with comments and string contents removed.</param>
    /// <param name="member">The member name, for example <c>.Value2</c>.</param>
    /// <returns><see langword="true"/> when an assignment is present.</returns>
    private static bool ContainsAssignment(string code, string member)
    {
        var needle = member + "=";
        var index = code.IndexOf(needle, StringComparison.Ordinal);
        while (index >= 0)
        {
            var after = index + needle.Length;
            if (after >= code.Length || code[after] != '=')
            {
                return true;
            }

            index = code.IndexOf(needle, after, StringComparison.Ordinal);
        }

        return false;
    }

    /// <summary>
    /// Returns the earliest index of any pattern, or -1 when none is present.
    /// </summary>
    /// <param name="code">Token text with comments and string contents removed.</param>
    /// <param name="patterns">Ordinal substrings to search for.</param>
    /// <returns>The earliest match index, or -1.</returns>
    private static int FirstPatternIndex(string code, string[] patterns)
    {
        var earliest = -1;
        foreach (var pattern in patterns)
        {
            var index = code.IndexOf(pattern, StringComparison.Ordinal);
            if (index >= 0 && (earliest < 0 || index < earliest))
            {
                earliest = index;
            }
        }

        return earliest;
    }

    /// <summary>
    /// Returns the index of the first assignment to a member, or -1 when the member is
    /// only ever compared.
    /// </summary>
    /// <param name="code">Token text with comments and string contents removed.</param>
    /// <param name="member">The member name, for example <c>.Value2</c>.</param>
    /// <returns>The index of the first assignment, or -1.</returns>
    /// <remarks>
    /// The index analogue of <see cref="ContainsAssignment"/>. The ordering rule compares
    /// a protection read against the first mutation, so an index a COMPARISON could
    /// produce would let a file whose first "mutation" is a comparison report a spurious
    /// guard-ordering violation -- and, in the other direction, would let a real
    /// assignment hide behind an earlier comparison and be excused.
    /// </remarks>
    private static int FirstAssignmentIndex(string code, string member)
    {
        var needle = member + "=";
        var index = code.IndexOf(needle, StringComparison.Ordinal);
        while (index >= 0)
        {
            var after = index + needle.Length;
            if (after >= code.Length || code[after] != '=')
            {
                return index;
            }

            index = code.IndexOf(needle, after, StringComparison.Ordinal);
        }

        return -1;
    }

    /// <summary>
    /// Returns the index of the first data-mutation shape in the token text, or
    /// <see cref="int.MaxValue"/> when there is none.
    /// </summary>
    /// <param name="code">Token text with comments and string contents removed.</param>
    /// <returns>The index of the first mutation, or <see cref="int.MaxValue"/>.</returns>
    /// <remarks>
    /// The assignment-only members are located with the same equality exclusion
    /// <see cref="ContainsMutationShape"/> uses, so "is there a mutation?" and "where
    /// is the first one?" cannot disagree -- which is what stops a comparison being
    /// reported as the mutation the guard-ordering rule is measured against.
    /// </remarks>
    private static int FirstMutationIndex(string code)
    {
        var earliest = int.MaxValue;

        foreach (string member in AssignedMutationMembers)
        {
            int index = FirstAssignmentIndex(code, member);
            if (index >= 0 && index < earliest)
            {
                earliest = index;
            }
        }

        foreach (var pattern in DataMutationPatterns)
        {
            var index = code.IndexOf(pattern, StringComparison.Ordinal);
            if (index >= 0 && index < earliest)
            {
                earliest = index;
            }
        }

        return earliest;
    }

    /// <summary>
    /// Strips comments, string contents, and whitespace from a source file:
    /// the remaining concatenated token text is what every rule matches
    /// against, so documentation and message text cannot influence a verdict.
    /// </summary>
    /// <param name="source">The C# source text.</param>
    /// <returns>The concatenated token text.</returns>
    private static string CodeOnly(string source) =>
        TokenText(CSharpSyntaxTree.ParseText(source).GetRoot());

    /// <summary>
    /// Concatenates the token text of a syntax node, replacing literal tokens
    /// with a placeholder so their contents are ignored.
    /// </summary>
    /// <param name="node">The node to flatten.</param>
    /// <returns>The concatenated token text.</returns>
    private static string TokenText(SyntaxNode node)
    {
        var builder = new StringBuilder();
        foreach (var token in node.DescendantTokens())
        {
            builder.Append(
                token.IsKind(SyntaxKind.StringLiteralToken)
                    || token.IsKind(SyntaxKind.InterpolatedStringTextToken)
                    || token.IsKind(SyntaxKind.CharacterLiteralToken)
                    ? "\"literal\""
                    : token.Text);
        }

        return builder.ToString();
    }

    /// <summary>
    /// Builds the checker's file-set shape from inline test sources.
    /// </summary>
    /// <param name="files">Repo-relative path and source pairs.</param>
    /// <returns>Repo-relative path → source text.</returns>
    private static Dictionary<string, string> Sources(params (string Path, string Source)[] files)
    {
        var sources = new Dictionary<string, string>(StringComparer.Ordinal);
        foreach (var (path, source) in files)
        {
            sources[path] = source;
        }

        return sources;
    }

    /// <summary>
    /// The declared read order for the shape-writer partial family.
    /// </summary>
    /// <remarks>
    /// <para>
    /// The classification and ordering rules below are written per adapter, not per file. A
    /// type split across partial files is still one adapter with one entry point, so its
    /// parts are concatenated under the primary path before the rules run. Without this a
    /// split would register the mutating half separately and could never satisfy "the guard
    /// read precedes the first mutation": the guard lives in the entry point's part, while
    /// the writes live in another.
    /// </para>
    /// <para>
    /// The order is declared rather than alphabetical because the order rule compares text
    /// positions. <c>Creation</c> holds <c>Create</c>, the registered entry method, so it
    /// must be read directly after the primary: an alphabetical read puts the appearance
    /// writes first and the guard read last, which fails the rule for a code order that is
    /// actually correct. An undeclared part fails the scan by name, so adding a partial
    /// file is a deliberate act rather than a silent loss of coverage.
    /// </para>
    /// </remarks>
    private static readonly string[] ShapeWriterPartOrder =
    [
        "ExcelShapeWriter.cs",
        "ExcelShapeWriter.Creation.cs",
        "ExcelShapeWriter.Update.cs",
        "ExcelShapeWriter.Identity.cs",
        "ExcelShapeWriter.Geometry.cs",
        "ExcelShapeWriter.Ownership.cs",
        "ExcelShapeWriter.Placement.cs",
        "ExcelShapeWriter.Host.cs",
        "ExcelShapeWriter.Appearance.cs",
        "ExcelShapeWriter.Text.cs",
    ];

    /// <summary>
    /// Reads every Office adapter source, keyed by its repo-relative path with
    /// forward slashes. The shape writer's partial family is folded, in the declared
    /// order, into its primary file.
    /// </summary>
    /// <returns>Repo-relative path → source text.</returns>
    private static Dictionary<string, string> ReadOfficeSources()
    {
        var directory = Path.Combine(LocateRepoRoot(), "src", "GanttCreator.Office");
        var files = Directory.GetFiles(directory, "*.cs")
            .ToDictionary(
                file => Path.GetFileName(file),
                File.ReadAllText,
                StringComparer.Ordinal);
        var sources = new Dictionary<string, string>(StringComparer.Ordinal);

        string primary = ShapeWriterPartOrder[0];
        foreach (string part in ShapeWriterPartOrder)
        {
            if (!files.ContainsKey(part))
            {
                throw new InvalidOperationException(
                    $"The declared shape-writer part {part} is missing from {OfficeSourceDirectory}.");
            }
        }

        foreach (string name in files.Keys)
        {
            if (name.StartsWith("ExcelShapeWriter.", StringComparison.Ordinal)
                && !ShapeWriterPartOrder.Contains(name, StringComparer.Ordinal))
            {
                throw new InvalidOperationException(
                    $"The shape-writer part {name} is not declared in ShapeWriterPartOrder.");
            }
        }

        sources[OfficeSourceDirectory + "/" + primary] = string.Join(
            Environment.NewLine,
            ShapeWriterPartOrder.Select(part => files[part]));

        foreach (var file in files)
        {
            if (ShapeWriterPartOrder.Contains(file.Key, StringComparer.Ordinal))
            {
                continue;
            }

            sources[OfficeSourceDirectory + "/" + file.Key] = file.Value;
        }

        return sources;
    }

    /// <summary>
    /// Walks up from the test binary until the repository root (the directory
    /// holding <c>GanttCreator.slnx</c>).
    /// </summary>
    /// <returns>The absolute repository root path.</returns>
    private static string LocateRepoRoot()
    {
        var dir = new DirectoryInfo(Path.GetDirectoryName(typeof(ProtectionGuardFirstTests).Assembly.Location)!);
        while (dir is not null)
        {
            if (File.Exists(Path.Combine(dir.FullName, "GanttCreator.slnx"))
                && Directory.Exists(Path.Combine(dir.FullName, "src")))
            {
                return dir.FullName;
            }

            dir = dir.Parent;
        }

        throw new DirectoryNotFoundException("Could not locate the repository root from the test binary.");
    }

    /// <summary>
    /// Locates a repository file by walking up from the test binary until the
    /// repository root (the directory holding <c>GanttCreator.slnx</c>).
    /// </summary>
    /// <param name="relativePath">Repo-relative path with forward slashes.</param>
    /// <returns>The absolute path.</returns>
    private static string LocateRepoFile(string relativePath)
    {
        var candidate = Path.Combine(
            LocateRepoRoot(),
            relativePath.Replace('/', Path.DirectorySeparatorChar));
        if (File.Exists(candidate))
        {
            return candidate;
        }

        throw new DirectoryNotFoundException($"Could not locate '{relativePath}' from the test binary.");
    }
}
