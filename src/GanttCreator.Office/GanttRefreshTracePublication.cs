using System.Diagnostics;
using System.Globalization;
using GanttCreator.Core;
using GanttCreator.Core.Scene;

namespace GanttCreator.Office;

/// <summary>Publishes the refresh trace lines (delta summary, phase timings, reconcile result, scene warnings).</summary>
internal sealed class GanttRefreshTracePublication
{
    private readonly Action<string>? _trace;
    private readonly bool _useDeltaCache;

    /// <summary>The scene role suffix that identifies a splitter band primitive.</summary>
    private const string _splitterBandRoleSuffix = ":splitter-band";

    internal GanttRefreshTracePublication(Action<string>? trace, bool useDeltaCache)
    {
        _trace = trace;
        _useDeltaCache = useDeltaCache;
    }

    /// <summary>
    /// Writes one diagnostic line summarising the delta decision this run will take,
    /// plus one line per splitter band with its desired rectangle and whether its
    /// payload matches the cached signature.
    /// </summary>
    /// <param name="desired">The complete desired shape set, translated from the scene.</param>
    /// <param name="previousSnapshot">The committed signature snapshot, or null when bypassed.</param>
    /// <param name="outline">The outline result of this run.</param>
    /// <param name="rowHeightsWritten">How many row heights this run wrote.</param>
    /// <param name="gridRowCount">How many body rows the measurement returned.</param>
    /// <remarks>
    /// <para>
    /// <b>What this distinguishes.</b> A splitter band whose scene rectangle is
    /// unchanged after a move or collapse produces a byte-identical payload, so the
    /// delta cache skips its update. That is correct only while the live shape still
    /// matches. Excel shapes are created with <c>Placement = xlMoveAndSize</c>, so the
    /// host itself moves and resizes them when rows are inserted, hidden, un-hidden,
    /// or re-heighted — and nothing invalidates the snapshot for that. The band line
    /// separates "the scene moved the band" (<c>sig=rewrite</c>) from "the scene left
    /// it exactly where it was" (<c>sig=match</c>), and the structural counters in the
    /// summary line say whether this run wrote row structure at all.
    /// </para>
    /// <para>
    /// Invariant culture and fixed order, so two runs are comparable in a log.
    /// </para>
    /// </remarks>
    internal void TraceRefreshSummary(
        List<OfficeShapeRequest> desired,
        ShapeDeltaSnapshot? previousSnapshot,
        OutlineGroupOutcome outline,
        int rowHeightsWritten,
        int gridRowCount)
    {
        if (_trace is null)
        {
            return;
        }

        int bands = 0;
        int skippedBands = 0;
        foreach (OfficeShapeRequest request in desired)
        {
            if (!request.PrimitiveId.EndsWith(_splitterBandRoleSuffix, StringComparison.Ordinal))
            {
                continue;
            }

            bands++;
            bool skipped = previousSnapshot is not null
                && previousSnapshot.Signatures.TryGetValue(request.PrimitiveId, out string? signature)
                && string.Equals(signature, ShapeDeltaCache.Signature(request), StringComparison.Ordinal);
            if (skipped)
            {
                skippedBands++;
            }

            RectD? bounds = request.Geometry.Bounds;
            string rect = bounds is { } value
                ? string.Create(
                    CultureInfo.InvariantCulture,
                    $"x={value.X:0.###} y={value.Y:0.###} w={value.Width:0.###} h={value.Height:0.###}")
                : "bounds=none";
            TraceRefresh(string.Create(
                CultureInfo.InvariantCulture,
                $"gantt.refresh band delta={_useDeltaCache} id={request.PrimitiveId} {rect} sig={(skipped ? "match" : "rewrite")}"));
        }

        TraceRefresh(string.Create(
            CultureInfo.InvariantCulture,
            $"gantt.refresh delta={_useDeltaCache} snapshot={previousSnapshot?.Signatures.Count ?? 0} desired={desired.Count} bands={bands} bands-skipped={skippedBands} outline-groups={outline.GroupsApplied} outline-ungrouped={outline.RowsUngrouped} heights-written={rowHeightsWritten} grid-rows={gridRowCount}"));
    }

    /// <summary>
    /// Writes the sub-phase timing line and the inputs a churn pass needs to be attributed.
    /// </summary>
    /// <param name="reconcile">The reconciliation result, carrying its own read/write split.</param>
    /// <param name="settings">The workbook's effective settings, read once at step 2.</param>
    /// <param name="timings">The sub-phase boundaries of this pass.</param>
    /// <remarks>
    /// <para>
    /// The existing <c>gantt.refresh timings</c> line answers "which coarse phase is
    /// expensive". This line separates the reads that share <c>read</c> and the three write
    /// costs that share <c>write</c>, and it names the two things a create/delete oscillation
    /// cannot otherwise be attributed without: the effective <c>HiddenColumns</c> setting
    /// (the panel-width input) and the exact ids the pass created and deleted.
    /// </para>
    /// <para>
    /// The id lists are bounded to ten entries so a full rebuild cannot flood the log. They
    /// are taken in plan order, which is deterministic (desired order for creates, ordinal
    /// order for deletes).
    /// </para>
    /// </remarks>
    internal void TraceRefreshPhases(
        ShapeReconcileOutcome reconcile,
        IReadOnlyDictionary<string, string> settings,
        PhaseTimings timings)
    {
        if (_trace is null)
        {
            return;
        }

        string hiddenColumns = settings.TryGetValue(GanttColumnVisibility.SettingKey, out string? raw)
            ? raw
            : string.Empty;
        ShapeReconcilePlan plan = reconcile.Plan;
        TraceRefresh(string.Create(
            CultureInfo.InvariantCulture,
            $"gantt.refresh phases ms table={ElapsedMs(timings.Started, timings.TableRead):0.#} config={ElapsedMs(timings.TableRead, timings.ConfigRead):0.#} guard={ElapsedMs(timings.ConfigRead, timings.Guard):0.#} columns={ElapsedMs(timings.Guard, timings.Columns):0.#} identity={ElapsedMs(timings.Columns, timings.Identity):0.#} types={ElapsedMs(timings.Identity, timings.Types):0.#} validate={ElapsedMs(timings.Types, timings.Validated):0.#} report={ElapsedMs(timings.Validated, timings.Report):0.#} outline={ElapsedMs(timings.Report, timings.Outline):0.#} duration={ElapsedMs(timings.Outline, timings.Duration):0.#} stylekey={ElapsedMs(timings.Duration, timings.StyleKey):0.#} heights={ElapsedMs(timings.StyleKey, timings.Heights):0.#} grid={ElapsedMs(timings.Heights, timings.Grid):0.#} request={ElapsedMs(timings.Grid, timings.Request):0.#} prewrite={ElapsedMs(timings.Built, timings.ReconcileStarted):0.#} ownedms={reconcile.OwnedMilliseconds:0.#} verify={reconcile.VerifyMilliseconds:0.#} ops={reconcile.OperationMilliseconds:0.#} hiddenColumns=\"{hiddenColumns}\" owned={reconcile.OwnedCount} createdIds={IdSample(plan.Of(ShapeReconcileAction.Create))} deletedIds={IdSample(plan.Of(ShapeReconcileAction.Delete))}"));
    }

    /// <summary>
    /// Joins up to ten primitive identifiers from one operation list, or <c>-</c> when empty.
    /// </summary>
    /// <param name="operations">The operations whose identifiers are wanted.</param>
    /// <returns>A comma-separated, bounded, deterministic sample.</returns>
    private static string IdSample(IReadOnlyList<ShapeReconcileOperation> operations)
    {
        if (operations.Count == 0)
        {
            return "-";
        }

        int count = Math.Min(operations.Count, 10);
        string[] ids = new string[count];
        for (int index = 0; index < count; index++)
        {
            ids[index] = operations[index].PrimitiveId;
        }

        return string.Join(',', ids);
    }

    /// <summary>
    /// Writes one diagnostic line naming what the reconciliation actually planned and
    /// completed, plus the phase timings of the pass.
    /// </summary>
    /// <param name="reconcile">The reconciliation result.</param>
    /// <param name="desiredCount">How many shapes the scene declared.</param>
    /// <param name="timings">The phase boundaries of this pass.</param>
    /// <remarks>
    /// The timings are what separate "the refresh is slow because the pipeline is
    /// expensive" from "the refresh is slow because the host writes are expensive" — the
    /// distinction the last optimisation decision turned on. Each figure is the elapsed
    /// milliseconds for one phase, in pipeline order.
    /// </remarks>
    internal void TraceReconcileResult(
        ShapeReconcileOutcome reconcile,
        int desiredCount,
        RefreshTimings timings)
    {
        if (_trace is null)
        {
            return;
        }

        ShapeReconcilePlan plan = reconcile.Plan;

        // geom= is the count of move-only updates (ADR-0053). It is the figure that says how
        // much of a pass was a relocation rather than a re-apply, and it is the only way to see
        // from the log that a promote moved 40 primitives instead of restyling them.
        int geometryOnly = plan.Operations.Count(operation =>
            operation.Action == ShapeReconcileAction.Update && operation.Scope == ShapeUpdateScope.Geometry);
        TraceRefresh(string.Create(
            CultureInfo.InvariantCulture,
            $"gantt.refresh result ok={reconcile.Succeeded} desired={desiredCount} updated={plan.Of(ShapeReconcileAction.Update).Count} geom={geometryOnly} created={plan.Of(ShapeReconcileAction.Create).Count} deleted={plan.Of(ShapeReconcileAction.Delete).Count} written={reconcile.CompletedCount} zorder={reconcile.ZOrderApplied} zorderms={reconcile.ZOrderMilliseconds:0.#} refusal={reconcile.Refusal?.ToString() ?? "none"}"));
        TraceRefresh(string.Create(
            CultureInfo.InvariantCulture,
            $"gantt.refresh timings ms read={ElapsedMs(timings.Started, timings.Read):0.#} validate={ElapsedMs(timings.Read, timings.Validated):0.#} sheet={ElapsedMs(timings.Validated, timings.WorksheetWrites):0.#} measure={ElapsedMs(timings.WorksheetWrites, timings.Measured):0.#} build={ElapsedMs(timings.Measured, timings.Built):0.#} write={ElapsedMs(timings.Built, timings.Written):0.#} total={ElapsedMs(timings.Started, timings.Written):0.#}"));
    }

    /// <summary>Elapsed milliseconds between two <see cref="Stopwatch"/> timestamps.</summary>
    private static double ElapsedMs(long from, long to) =>
        Stopwatch.GetElapsedTime(from, to).TotalMilliseconds;

    /// <summary>Writes one trace line, or does nothing when no sink is wired.</summary>
    /// <param name="message">The line to write.</param>
    private void TraceRefresh(string message) => _trace?.Invoke(message);

    /// <summary>
    /// Writes the scene warning summary for this pass: the count and the distinct
    /// codes, with their occurrence counts.
    /// </summary>
    /// <param name="warnings">The warnings from the successfully built scene.</param>
    /// <remarks>
    /// <para>
    /// Codes are grouped and ordered ordinally, so the line is byte-identical across
    /// refreshes that produce the same warnings.
    /// </para>
    /// <para>
    /// Owner ids are deliberately omitted. The rolling log redacts long hex tokens,
    /// so a row id is written as <c>[token]</c> and cannot be correlated on disk;
    /// the codes answer the first diagnostic question ("did the scene decline a
    /// label, and was the reason no-space or a dependency refusal?"), and the
    /// <c>createdIds</c>/<c>deletedIds</c> sample on the phases line answers the
    /// second ("did the shape exist before this pass?").
    /// </para>
    /// <para>
    /// The distinct-code list is bounded like the id samples beside it, so a
    /// pathological scene cannot flood the log.
    /// </para>
    /// </remarks>
    internal void TraceSceneWarnings(IReadOnlyList<SceneWarning> warnings)
    {
        if (_trace is null)
        {
            return;
        }

        string codes = warnings.Count == 0
            ? "-"
            : string.Join(
                ",",
                warnings
                    .GroupBy(warning => warning.Code, StringComparer.Ordinal)
                    .OrderBy(group => group.Key, StringComparer.Ordinal)
                    .Take(10)
                    .Select(group => string.Create(CultureInfo.InvariantCulture, $"{group.Key}:{group.Count()}")));

        // The first few messages are logged too. A code alone says a label was
        // dropped; the message carries the measured gap and the requested side, so
        // a missing date label is diagnosable from the log without a second run.
        // Quotes are replaced so the line keeps its simple key/value shape, and the
        // sample is bounded like the code list.
        string messages = warnings.Count == 0
            ? "-"
            : string.Join(
                "|",
                warnings
                    .Take(3)
                    .Select(warning => warning.Message.Replace('"', '\'')));

        // v=2 identifies the build that also carries the label-scoping and
        // measured-gap diagnostics. Without a version a live report cannot tell
        // whether a reload picked up the current add-in, which is exactly the
        // ambiguity a repeated symptom creates.
        TraceRefresh(string.Create(
            CultureInfo.InvariantCulture,
            $"gantt.refresh warnings v=2 n={warnings.Count} codes={codes} first=\"{messages}\""));
    }
}
