using GanttCreator.Core;
using GanttCreator.Core.Scene;

namespace GanttCreator.Office.ContractTests;

/// <summary>
/// R4.8A: the refresh orchestrator's pipeline contract, proven without Excel.
/// </summary>
/// <remarks>
/// <para>
/// The three claims under test are D2 (the order is fixed), D3 (every validation and
/// scene step completes before any shape mutation), and D1 (a failure anywhere leaves
/// the previous chart untouched). All three are only observable because every
/// collaborator is a port: the test injects a refusal at a chosen step and inspects
/// the shape port's recorded calls.
/// </para>
/// <para>
/// <b>Why a refusal at <em>each</em> step, not one.</b> A single early failure would
/// pass even if the later steps were reordered behind it, because nothing after the
/// failure would run. Injecting at every step is what makes the ordering claim
/// real: each one proves the steps before it ran and the shape port was untouched.
/// </para>
/// </remarks>
public partial class GanttRefreshOrchestratorTests
{
    [Fact]
    public void A_pending_change_batch_still_reads_and_validates_the_complete_table()
    {
        RefreshFakes fakes = new()
        {
            Rows =
            [
                Row(1, null, "As-Planned Activity", "Design", new DateOnly(2024, 1, 8), new DateOnly(2024, 1, 19)),
                Row(2, null, "Not a chart type", "Invalid row", new DateOnly(2024, 1, 8), new DateOnly(2024, 1, 19)),
            ],
        };
        GanttRefreshOrchestrator orchestrator = fakes.BuildOrchestrator();

        GanttRefreshOutcome outcome = orchestrator.Refresh(RefreshFakes.DefaultContext);

        // Partial render: the valid row plots, the invalid row is skipped with a
        // fill. The refresh succeeds; the issues are carried on the outcome for the
        // caller to surface (warnings panel, status bar).
        Assert.True(outcome.Succeeded, "refusal=" + outcome.Refusal + " msg=" + outcome.Message);

        // One full read. The pending batch does NOT cause a second read — identity
        // repair and the type-change normaliser report zero writes here, and re-reading
        // the whole table for a no-op was a redundant slot on every refresh.
        Assert.Equal(1, fakes.TableReadCount);
        Assert.Equal(0, fakes.TargetedTableReadCount);
        Assert.NotEmpty(fakes.Shapes.Calls);
        Assert.Contains(outcome.ValidationIssues, issue => issue.RowNumber == 2);
    }

    [Fact]
    public void An_unreadable_duration_mode_refuses_before_any_mutation()
    {
        RefreshFakes fakes = new()
        {
            Rows = ValidRows(),
            Settings = new Dictionary<string, string>(StringComparer.Ordinal)
            {
                [GanttDurationModes.SettingKey] = "Working",
            },
        };

        GanttRefreshOutcome outcome = fakes.BuildOrchestrator().Refresh(RefreshFakes.DefaultContext);

        Assert.Equal(GanttRefreshRefusal.ConfigurationUnreadable, outcome.Refusal);
        Assert.Empty(fakes.Shapes.Calls);
    }

    [Fact]
    public void A_working_day_refresh_carries_the_zero_day_warning_and_writes_the_suffixed_text()
    {
        // 2026-04-18 is a Saturday and 2026-04-19 a Sunday, so the span contains no
        // working day: the value is legal, and the finding is the warning R5.25 adds.
        RefreshFakes fakes = new()
        {
            Rows =
            [
                Row(
                    rowNumber: 1,
                    id: null,
                    type: "As-Planned Activity",
                    description: "Weekend",
                    start: new DateOnly(2026, 4, 18),
                    finish: new DateOnly(2026, 4, 19)),
            ],
            Settings = new Dictionary<string, string>(StringComparer.Ordinal)
            {
                [GanttDurationModes.SettingKey] = nameof(GanttDurationMode.WorkingDays),
            },
        };

        GanttRefreshOutcome outcome = fakes.BuildOrchestrator().Refresh(RefreshFakes.DefaultContext);

        Assert.True(outcome.Succeeded, "refusal=" + outcome.Refusal + " msg=" + outcome.Message);
        Assert.Contains(
            outcome.ValidationIssues,
            issue => issue.Code == GanttValidationCodes.DurationNoWorkingDays
                && issue.Severity == GanttValidationSeverity.Warning
                && issue.Field == "Duration");
        Assert.Equal("0 w/d", Assert.Single(fakes.LastDurationPlan!.Writes).Text);

        // The finding must also reach the single highlight pass, anchored on the Duration
        // column, which is what paints the cell amber.
        int durationColumn = GanttTableSchema.Default.Columns.ToList()
            .FindIndex(column => column.Name == "Duration") + 1;
        IReadOnlyList<HighlightTarget> targets = Assert.Single(fakes.HighlightReconciliations);
        Assert.Contains(
            targets,
            target => target.Row == 1
                && target.Column == durationColumn
                && target.Severity == GanttValidationSeverity.Warning);
    }

    [Fact]
    public void A_successful_full_reconciliation_clears_the_pending_change_batch()
    {
        RefreshFakes fakes = RowsFakes();
        ChangeTracker tracker = new();
        tracker.Record(1, 4, null, "As-Planned Activity");

        GanttRefreshOutcome outcome = fakes.BuildOrchestratorWithChanges(tracker).Refresh(RefreshFakes.DefaultContext);

        Assert.True(outcome.Succeeded, "refusal=" + outcome.Refusal + " msg=" + outcome.Message);
        Assert.False(tracker.HasChanges);
        Assert.NotEmpty(fakes.Shapes.Calls);
    }

    /// <summary>One valid planned activity, enough for a scene to be built.</summary>
    private static GanttRowDto[] ValidRows() =>
    [
        Row(
            rowNumber: 1,
            id: null,
            type: "As-Planned Activity",
            description: "Design",
            start: new DateOnly(2024, 1, 8),
            finish: new DateOnly(2024, 1, 19)),
    ];

    /// <summary>
    /// Builds a row DTO in the positional form the reader produces.
    /// </summary>
    /// <remarks>
    /// The identifiers are the catalogue's own shape — <c>G-</c> followed by 32 hex
    /// characters. A short readable id like <c>"A1"</c> is <em>rejected</em> by the
    /// validator, so a fixture using one exercises the "blocking error" path and
    /// never reaches the scene at all. That is a real constraint of the schema, not a
    /// quirk of the test helper.
    /// </remarks>
    /// <summary>
    /// A successful refresh reconciles an EMPTY highlight target list, clearing stale
    /// row/cell indicators.
    /// </summary>
    /// <remarks>
    /// <para>
    /// <b>The reported defect, pinned at the seam that caused it.</b> In a live F5
    /// session on 2026-10-04 the cell notes survived a Refresh: Validate wrote them and
    /// Refresh never touched them, because <c>IGanttValidationReporter</c> had zero
    /// references in <c>GanttRefreshOrchestrator</c> and was not a constructor
    /// parameter. The user fixed the row, pressed Refresh, and the stale note was still
    /// there — which reads as the fix not having registered.
    /// </para>
    /// <para>
    /// The assertion is on the LIST, not merely that the reporter was called. An empty
    /// list is the whole mechanism, because the reporter clears the notes it owns on
    /// every call; a refresh that reported only when it had findings would leave the
    /// stale note exactly in place.
    /// </para>
    /// </remarks>
    [Fact]
    public void A_successful_refresh_reconciles_empty_highlights_to_clear_stale_indicators()
    {
        (RefreshFakes fakes, GanttRefreshOrchestrator orchestrator) = Ready();

        GanttRefreshOutcome outcome = orchestrator.Refresh(RefreshFakes.DefaultContext);

        Assert.True(outcome.Succeeded, "refusal=" + outcome.Refusal);
        IReadOnlyList<HighlightTarget> reported = Assert.Single(fakes.HighlightReconciliations);
        Assert.Empty(reported);
    }

    /// <summary>
    /// A refresh that finds a blocking error still highlights its row — and with no chart on
    /// the sheet it renders the EMPTY chart and says why (owner ruling 2026-11-16).
    /// </summary>
    /// <remarks>
    /// <para>
    /// The counterweight to the empty-list assertion above, and the reason the reporter is
    /// called before the render decision rather than after it: a blocked refresh must show the
    /// CURRENT error set, not the previous one.
    /// </para>
    /// <para>
    /// The empty-chart half is the first-Add case — one scaffold row, no dates, nothing else on
    /// the sheet. It used to raise a modal error for a normal step, with no chart to protect;
    /// the decision now depends on whether a chart EXISTS, and the reason the plot is blank is
    /// carried by the scene so the Warnings panel can report it after the dialog would have gone.
    /// </para>
    /// </remarks>
    [Fact]
    public void A_blocked_refresh_with_no_chart_highlights_its_errors_and_renders_an_empty_chart()
    {
        RefreshFakes fakes = new()
        {
            Rows =
            [
                Row(1, string.Empty, "As-Planned Activity", "Design", new DateOnly(2024, 1, 8), new DateOnly(2024, 1, 19)),
            ],
        };
        GanttRefreshOrchestrator orchestrator = fakes.BuildOrchestrator();

        GanttRefreshOutcome outcome = orchestrator.Refresh(RefreshFakes.DefaultContext);

        Assert.True(outcome.Succeeded, "refusal=" + outcome.Refusal);

        IReadOnlyList<HighlightTarget> reported = Assert.Single(fakes.HighlightReconciliations);
        Assert.Contains(reported, target => target.Row == 1);

        // The reason a blank plot is blank lives in the scene, not in a dialog.
        Assert.Contains(
            outcome.Warnings,
            warning => warning.Code == GanttCreator.Core.Scene.SceneWarningCodes.EmptyChart);

        // The frame and its period bands ARE what an empty chart draws (owner ruling
        // 2026-11-16: "frame and bands, no bars"), so the chart-owned primitives are expected.
        // What must not appear is any ROW-owned entity: a bar, milestone, label or delineator.
        Assert.DoesNotContain(
            fakes.Shapes.Calls,
            call => call.StartsWith("Create:", StringComparison.Ordinal)
                && !call["Create:".Length..].StartsWith("chart:", StringComparison.Ordinal));
    }

    /// <summary>
    /// A refusal to maintain the notes stops the refresh before anything is rendered.
    /// </summary>
    /// <remarks>
    /// The positive case for the new <c>ValidationNotesRefused</c> branch, in the same
    /// commit as the branch. Swallowing this refusal would leave the sheet showing the
    /// previous report while the chart silently stayed put, which is the least
    /// explainable state the pipeline can produce. The zero shape calls are the point:
    /// the user keeps their last valid chart and gets told why nothing changed.
    /// </remarks>
    [Fact]
    public void A_refused_highlight_update_stops_the_refresh_before_any_shape_is_touched()
    {
        (RefreshFakes fakes, GanttRefreshOrchestrator orchestrator) = Ready();
        fakes.WarningHighlightsRefused = true;

        GanttRefreshOutcome outcome = orchestrator.Refresh(RefreshFakes.DefaultContext);

        Assert.False(outcome.Succeeded);
        Assert.Equal(GanttRefreshRefusal.ValidationNotesRefused, outcome.Refusal);

        // D3: the refusal happens before the single shape-mutating step.
        Assert.Empty(fakes.Shapes.Calls);
        Assert.Equal(0, outcome.DurationCellsWritten);
        Assert.Equal(0, outcome.ShapesWritten);
    }

    /// <summary>
    /// An orchestrator with no reporter wired still refreshes, so a caller that has no
    /// workbook to annotate is not forced to construct one.
    /// </summary>
    /// <remarks>
    /// The counterweight that keeps the new dependency additive. Every other optional
    /// collaborator in this constructor was made optional for the same reason, and a
    /// required parameter here would have broken each existing caller including the
    /// composition root.
    /// </remarks>
    [Fact]
    public void A_refresh_with_no_reporter_wired_still_succeeds()
    {
        RefreshFakes fakes = new()
        {
            Rows =
            [
                Row(1, null, "As-Planned Activity", "Design", new DateOnly(2024, 1, 8), new DateOnly(2024, 1, 19)),
            ],
        };
        GanttRefreshOrchestrator orchestrator = fakes.BuildOrchestratorWithWarningHighlighter(null);

        GanttRefreshOutcome outcome = orchestrator.Refresh(RefreshFakes.DefaultContext);

        Assert.True(outcome.Succeeded, "refusal=" + outcome.Refusal + " msg=" + outcome.Message);
        Assert.Empty(fakes.HighlightReconciliations);
    }

    private static GanttRowDto Row(
        int rowNumber,
        string? id,
        string type,
        string description,
        DateOnly? start,
        DateOnly? finish,
        string? styleKey = null) =>
        new(
            rowNumber,
            id ?? NewId(),
            NewId(),
            0,
            type,
            description,
            start,
            finish,
            parentId: null,
            styleKey: styleKey,
            labelPositionText: null,
            fillColourText: null,
            strokeColourText: null,
            visible: true,
            sortOrder: null);

    /// <summary>A well-formed row identifier, in the catalogue's <c>G-</c> + hex shape.</summary>
    private static string NewId() => $"G-{Interlocked.Increment(ref s_nextId):x32}";

    private static int s_nextId;

    /// <summary>A refresh whose rows are valid, over the fresh fakes.</summary>
    /// <summary>
    /// An automatic pass runs the classification step but declines its repair.
    /// </summary>
    /// <remarks>
    /// Owner ruling 2026-11-20. The step still runs, so the pass order and the phase trace are
    /// unchanged; what changes is that the port makes no host call. The positive control beside it
    /// proves the flag is not simply always false.
    /// </remarks>
    [Fact]
    public void An_automatic_pass_declines_the_column_classification_repair()
    {
        RefreshFakes fakes = new();

        _ = fakes.BuildOrchestratorDecliningColumnRepair().Refresh(RefreshFakes.DefaultContext);

        Assert.False(fakes.ColumnRepairRequested);
        Assert.Contains("Columns", fakes.Steps);
    }

    /// <summary>An explicit Refresh still repairs the column classification.</summary>
    [Fact]
    public void An_explicit_refresh_still_repairs_the_column_classification()
    {
        RefreshFakes fakes = new();

        _ = fakes.BuildOrchestrator().Refresh(RefreshFakes.DefaultContext);

        Assert.True(fakes.ColumnRepairRequested);
    }

    /// <summary>A fresh fakes set seeded with one valid planned activity row.</summary>
    private static RefreshFakes RowsFakes() => new() { Rows = ValidRows() };

    private static (RefreshFakes Fakes, GanttRefreshOrchestrator Orchestrator) Ready()
    {
        RefreshFakes fakes = RowsFakes();
        return (fakes, fakes.BuildOrchestrator());
    }

    /// <summary>
    /// The row-height normaliser is handed the <c>Type</c> column the refresh already
    /// read, so it does not read one cell per body row through COM after the fact.
    /// </summary>
    /// <remarks>
    /// <para>
    /// The assertion is on the ARGUMENT, not on a call count. The normaliser still walks
    /// every body row for its height; the saving is the per-row Type read it no longer
    /// issues, and the only way to prove that from outside is to see the column arrive.
    /// </para>
    /// <para>
    /// The fixture is one row because this fake's style registry holds one style and its
    /// lane anchors need the single-lane layout the other tests use; the body-index
    /// mapping of the projection, and the type-to-token decision it feeds, are pinned by
    /// the height-normaliser depth tests, where the host and the caller can be made to
    /// disagree on purpose.
    /// </para>
    /// </remarks>
    [Fact]
    public void The_row_height_normaliser_is_handed_the_bulk_read_type_texts()
    {
        RefreshFakes fakes = RowsFakes();

        GanttRefreshOutcome outcome = fakes.BuildOrchestrator().Refresh(RefreshFakes.DefaultContext);

        Assert.True(outcome.Succeeded, "refusal=" + outcome.Refusal + " msg=" + outcome.Message);
        Assert.Equal(["As-Planned Activity"], fakes.LastTypeTexts);
    }

    /// <summary>
    /// The heights the normalisation measured reach the panel measurement, so the panel
    /// does not read every body row again for figures this refresh already holds.
    /// </summary>
    /// <remarks>
    /// The chain matters more than either port on its own: the normaliser returns its
    /// measurement, and the orchestrator has to pass it on. A normaliser that returned the
    /// figures to a caller that dropped them would look identical from either port's own
    /// test, and the second read would survive unnoticed.
    /// </remarks>
    [Fact]
    public void The_panel_measurement_is_handed_the_heights_the_normalisation_measured()
    {
        RefreshFakes fakes = new()
        {
            Rows = ValidRows(),
            RowHeightBodyHeights = [18d],
        };

        GanttRefreshOutcome outcome = fakes.BuildOrchestrator().Refresh(RefreshFakes.DefaultContext);

        Assert.True(outcome.Succeeded, "refusal=" + outcome.Refusal + " msg=" + outcome.Message);
        Assert.Equal([18d], fakes.LastMeasuredBodyHeightsPt);
    }

    [Fact]
    public void Scheduled_refresh_skips_unchanged_shape_writes_and_explicit_refresh_forces_full_updates()
    {
        RefreshFakes fakes = RowsFakes();
        ShapeDeltaCache cache = new();

        GanttRefreshOutcome first = fakes.BuildOrchestratorWithDeltaCache(cache).Refresh(RefreshFakes.DefaultContext);
        Assert.True(first.Succeeded, "first refresh refused: " + first.Refusal);
        Assert.NotNull(cache.Snapshot);
        int shapeWritesAfterFirst = fakes.Shapes.ShapeCalls.Count;
        int zOrderCallsAfterFirst = fakes.Shapes.ZOrderLists.Count;

        GanttRefreshOutcome scheduled = fakes.BuildOrchestratorWithDeltaCache(cache).Refresh(RefreshFakes.DefaultContext);

        Assert.True(scheduled.Succeeded, "scheduled refresh refused: " + scheduled.Refusal);
        Assert.Equal(shapeWritesAfterFirst, fakes.Shapes.ShapeCalls.Count);
        Assert.Equal(zOrderCallsAfterFirst, fakes.Shapes.ZOrderLists.Count);

        GanttRefreshOutcome explicitRefresh = fakes.BuildOrchestratorWithDeltaCache(cache, useDeltaCache: false).Refresh(RefreshFakes.DefaultContext);

        Assert.True(explicitRefresh.Succeeded, "explicit refresh refused: " + explicitRefresh.Refusal);
        Assert.True(fakes.Shapes.ShapeCalls.Count > shapeWritesAfterFirst);
        Assert.Equal(zOrderCallsAfterFirst + 1, fakes.Shapes.ZOrderLists.Count);
        Assert.NotNull(cache.Snapshot);
    }

    /// <summary>
    /// A pass handed a chart reads THAT chart and keys its delta cache by it (ADR-0078 D7).
    /// </summary>
    /// <remarks>
    /// The automatic path captures the owning chart at change-event time and transports it here,
    /// because by the time the debounced pass runs the user may already be looking at a different
    /// sheet. Two claims are load-bearing: the reader is asked for the captured chart rather than
    /// the first match, and the delta cache commits under that chart instead of the default bucket,
    /// so a second chart cannot see the first chart's signatures and skip its writes. The
    /// default-chart half proves the two buckets stay separate in the other direction.
    /// </remarks>
    [Fact]
    public void A_pass_handed_a_chart_reads_that_chart_and_keys_its_delta_cache_by_it()
    {
        RefreshFakes fakes = RowsFakes();
        ShapeDeltaCache cache = new();
        GanttChartRef chart = new(GanttChartId.New(), "Gantt Data (2)", "tblGanttData_2");

        GanttRefreshOutcome chartPass = fakes.BuildOrchestratorWithDeltaCache(cache).Refresh(ChartContext.Create(chart));

        Assert.True(chartPass.Succeeded, "refusal=" + chartPass.Refusal + " msg=" + chartPass.Message);
        Assert.Equal(chart, fakes.LastChartRequested);
        Assert.Equal(1, fakes.ChartReadCount);
        Assert.NotNull(cache.SnapshotFor(chart));

        // The default bucket stayed empty, so nothing keyed this chart's payloads globally.
        Assert.Null(cache.SnapshotFor(chart: null));

        GanttRefreshOutcome defaultPass = fakes.BuildOrchestratorWithDeltaCache(cache).Refresh(RefreshFakes.DefaultContext);

        Assert.True(defaultPass.Succeeded, "refusal=" + defaultPass.Refusal + " msg=" + defaultPass.Message);

        // The default chart is a real chart (ADR-0078 D1), so its pass reads it BY NAME — one more
        // chart-scoped read — and commits the default bucket. (The conservative whole-cache
        // invalidate before its own mutation also drops the other chart's snapshot, which is why
        // this test does not assert it survives.)
        Assert.Equal(2, fakes.ChartReadCount);
        Assert.Equal(RefreshFakes.DefaultContext.Chart, fakes.LastChartRequested);
        Assert.NotNull(cache.SnapshotFor(chart: null));
    }

    /// <summary>
    /// ADR-0078 D4: the pass hands its chart to every table-reading writer and to the panel
    /// measurement, so a duplicated chart's refresh cannot normalise, group, restyle, measure or
    /// rekey the FIRST chart's table.
    /// </summary>
    /// <remarks>
    /// The last chart-scoped call in one pass is the panel measurement, so this asserts the
    /// chart the pass was given reached the port family at all; the individual ports are the same
    /// fakes the step-order facts already exercise.
    /// </remarks>
    [Fact]
    public void A_pass_handed_a_chart_threads_it_into_every_reader_writer_port()
    {
        RefreshFakes fakes = RowsFakes();
        GanttChartRef chart = new(GanttChartId.New(), "Gantt Data (2)", "tblGanttData_2");

        GanttRefreshOutcome outcome = fakes.BuildOrchestrator().Refresh(ChartContext.Create(chart));

        Assert.True(outcome.Succeeded, "refusal=" + outcome.Refusal);
        Assert.Equal(chart, fakes.LastPortChart);
    }

    /// <summary>
    /// A refresh traces its delta decision, the structural writes of the run, and the
    /// reconciliation result — the evidence a skipped shape needs.
    /// </summary>
    /// <remarks>
    /// <para>
    /// <b>Why this test exists.</b> The reported defect is a splitter band left
    /// stretched after a collapsed group moved past it: the scheduled refresh said
    /// nothing, and the manual Refresh fixed it. The two paths differ only in the
    /// delta snapshot, so the log has to name (a) whether this run used the snapshot,
    /// (b) what structural writes it made, and (c) how many shape writes it actually
    /// issued. Without those three facts the cause can only be guessed.
    /// </para>
    /// <para>
    /// The second scheduled run is the load-bearing half: every payload is unchanged,
    /// so the result line must report <c>written=0</c> while still naming the desired
    /// count. That is exactly the state in which a live shape Excel moved on its own
    /// would stay stale, and it is now visible in the log rather than inferred.
    /// </para>
    /// </remarks>
    [Fact]
    public void A_scheduled_refresh_traces_its_delta_decision_and_reconcile_result()
    {
        RefreshFakes fakes = RowsFakes();
        ShapeDeltaCache cache = new();
        List<string> trace = [];

        GanttRefreshOutcome first = fakes.BuildOrchestratorWithDeltaCache(cache, trace: trace.Add).Refresh(RefreshFakes.DefaultContext);
        Assert.True(first.Succeeded, "first refresh refused: " + first.Refusal);
        Assert.Contains(
            trace,
            line => line.Contains("gantt.refresh delta=True", StringComparison.Ordinal));

        trace.Clear();
        GanttRefreshOutcome scheduled = fakes.BuildOrchestratorWithDeltaCache(cache, trace: trace.Add).Refresh(RefreshFakes.DefaultContext);
        Assert.True(scheduled.Succeeded, "scheduled refresh refused: " + scheduled.Refusal);
        Assert.Contains(
            trace,
            line => line.Contains("gantt.refresh result ok=True", StringComparison.Ordinal)
                && line.Contains("written=0", StringComparison.Ordinal));

        trace.Clear();
        GanttRefreshOutcome explicitRefresh = fakes
            .BuildOrchestratorWithDeltaCache(cache, useDeltaCache: false, trace: trace.Add)
            .Refresh(RefreshFakes.DefaultContext);
        Assert.True(explicitRefresh.Succeeded, "explicit refresh refused: " + explicitRefresh.Refusal);
        Assert.Contains(
            trace,
            line => line.Contains("gantt.refresh delta=False", StringComparison.Ordinal));
    }

    /// <summary>
    /// A refresh writes the sub-phase line the performance investigation reads: the split
    /// reads, the three write costs, the visibility input, and the exact ids a churn pass
    /// moved.
    /// </summary>
    /// <remarks>
    /// The existing <c>timings</c> line cannot say which read is expensive or whether a
    /// create/delete pass is following a column-visibility change, because it aggregates
    /// six steps into <c>read</c> and does not name the setting that moves the panel. This
    /// fact pins the fields the log parser depends on, not their values.
    /// </remarks>
    [Fact]
    public void A_refresh_traces_its_sub_phases_and_the_visibility_input()
    {
        RefreshFakes fakes = new()
        {
            Rows = ValidRows(),
            Settings = new Dictionary<string, string>
            {
                [GanttColumnVisibility.SettingKey] = "Description",
            },
        };
        List<string> trace = [];

        GanttRefreshOutcome outcome = fakes
            .BuildOrchestratorWithDeltaCache(new ShapeDeltaCache(), trace: trace.Add)
            .Refresh(RefreshFakes.DefaultContext);

        Assert.True(outcome.Succeeded, "refresh refused: " + outcome.Refusal);
        string phases = Assert.Single(
            trace,
            line => line.StartsWith("gantt.refresh phases ms ", StringComparison.Ordinal));
        Assert.Contains("hiddenColumns=\"Description\"", phases, StringComparison.Ordinal);
        Assert.Contains(" owned=", phases, StringComparison.Ordinal);
        Assert.Contains("ownedms=", phases, StringComparison.Ordinal);
        Assert.Contains("verify=", phases, StringComparison.Ordinal);
        Assert.Contains("ops=", phases, StringComparison.Ordinal);
        Assert.Contains("createdIds=", phases, StringComparison.Ordinal);
        Assert.Contains("deletedIds=", phases, StringComparison.Ordinal);
    }

    /// <summary>
    /// A refresh traces the scene's warning summary, so a label the scene declined to
    /// emit is visible in the log rather than only in the ribbon's Warnings panel.
    /// </summary>
    /// <remarks>
    /// This answers a live report: "the date label vanished although there was
    /// space". Before this line the log contained no scene warning at all, so a
    /// reader could not tell a geometry suppression from a label that was never
    /// requested. A clean pass still writes the line (<c>n=0</c>), because absence is
    /// itself the fact a diagnosis needs when a warning is expected.
    /// </remarks>
    [Fact]
    public void A_refresh_traces_the_scene_warning_summary()
    {
        RefreshFakes fakes = RowsFakes();
        List<string> trace = [];

        GanttRefreshOutcome outcome = fakes
            .BuildOrchestratorWithDeltaCache(new ShapeDeltaCache(), trace: trace.Add)
            .Refresh(RefreshFakes.DefaultContext);

        Assert.True(outcome.Succeeded, "refresh refused: " + outcome.Refusal);
        string summary = Assert.Single(
            trace,
            line => line.StartsWith("gantt.refresh warnings ", StringComparison.Ordinal));
        Assert.Contains($" n={outcome.Warnings.Count} ", summary, StringComparison.Ordinal);
        Assert.Contains("codes=", summary, StringComparison.Ordinal);
    }

    /// <summary>
    /// A scheduled refresh does not blindly rewrite every shape just because it wrote
    /// row structure: it verifies the live shapes and writes only the drifted ones.
    /// </summary>
    /// <remarks>
    /// The earlier interim rule forced a full reconcile on any structural write, which
    /// made the cache stop paying exactly on the refreshes the user performs most.
    /// Verified skip replaces it: the same certainty, at a few property reads per
    /// unchanged shape.
    /// </remarks>
    [Fact]
    public void A_structural_write_does_not_bypass_verified_skips()
    {
        RefreshFakes fakes = RowsFakes();
        ShapeDeltaCache cache = new();

        // The result line reports the move-only count (ADR-0053). A pass with no
        // geometry-only updates says geom=0 rather than omitting the field, so a reader of
        // the log never has to guess which build produced the line.
        List<string> trace = [];
        Assert.True(fakes.BuildOrchestratorWithDeltaCache(cache, trace: trace.Add).Refresh(RefreshFakes.DefaultContext).Succeeded);
        Assert.Contains(
            trace,
            line => line.Contains("gantt.refresh result ok=True", StringComparison.Ordinal)
                && line.Contains("geom=", StringComparison.Ordinal));
        int writesAfterFirst = fakes.Shapes.ShapeCalls.Count;

        fakes.RowHeightsWritten = 2;
        fakes.OutlineGroupsApplied = 1;
        GanttRefreshOutcome second = fakes.BuildOrchestratorWithDeltaCache(cache).Refresh(RefreshFakes.DefaultContext);

        Assert.True(second.Succeeded, "refused: " + second.Refusal + " " + second.Message);
        Assert.Equal(writesAfterFirst, fakes.Shapes.ShapeCalls.Count);
        Assert.True(fakes.Shapes.GeometryMatchChecks > 0, "the candidates must be verified against the host");
    }

    /// <summary>
    /// An explicit refresh rewrites a shape whose live geometry drifted, even though the
    /// scene payload is byte-identical.
    /// </summary>
    /// <remarks>
    /// Owner ruling 2026-11-20 moved this repair off the scheduled path: the chart's shapes are
    /// locked, so a shape that moved while the measured layout is unchanged can only have been
    /// moved by hand, and the explicit Refresh is what repairs a manual edit. This test pins the
    /// repair itself, on the path that owns it.
    /// </remarks>
    [Fact]
    public void An_explicit_refresh_rewrites_a_shape_whose_live_geometry_drifted()
    {
        RefreshFakes fakes = RowsFakes();
        ShapeDeltaCache cache = new();

        Assert.True(fakes.BuildOrchestratorWithDeltaCache(cache).Refresh(RefreshFakes.DefaultContext).Succeeded);
        int writesAfterFirst = fakes.Shapes.ShapeCalls.Count;
        string drifted = fakes.Shapes.Requests.Keys.First();
        _ = fakes.Shapes.DriftedGeometry.Add(drifted);

        GanttRefreshOutcome second = fakes
            .BuildOrchestratorWithDeltaCache(cache, useDeltaCache: false)
            .Refresh(RefreshFakes.DefaultContext);

        Assert.True(second.Succeeded, "refused: " + second.Refusal + " " + second.Message);
        Assert.Contains(
            fakes.Shapes.ShapeCalls,
            call => string.Equals(call, "Update:" + drifted, StringComparison.Ordinal));
        Assert.True(fakes.Shapes.ShapeCalls.Count > writesAfterFirst);
    }

    /// <summary>
    /// A scheduled refresh whose measured layout is unchanged does not repair a hand-moved shape.
    /// </summary>
    /// <remarks>
    /// <para>
    /// Owner ruling 2026-11-20: the shapes are locked, so a hand-moved shape means the user
    /// deliberately unlocked the chart and edited it, and an automatic pass must not fight that.
    /// The visible win is that the 148 geometry verifications a converged pass used to pay
    /// disappear — and the lose-nothing argument is that host-driven drift (an inserted, deleted,
    /// hidden or re-heighted row, a resized column) changes the measured layout, which makes the
    /// fingerprint differ and puts the verification back.
    /// </para>
    /// <para>
    /// This is the positive test for that claim: it asserts the scheduled pass reads NO geometry,
    /// which also proves the fingerprint was recorded and matched.
    /// </para>
    /// </remarks>
    [Fact]
    public void A_scheduled_pass_with_an_unchanged_layout_does_not_repair_a_hand_moved_shape()
    {
        RefreshFakes fakes = RowsFakes();
        ShapeDeltaCache cache = new();

        Assert.True(fakes.BuildOrchestratorWithDeltaCache(cache).Refresh(RefreshFakes.DefaultContext).Succeeded);
        int writesAfterFirst = fakes.Shapes.ShapeCalls.Count;
        int checksAfterFirst = fakes.Shapes.GeometryMatchChecks;
        string moved = fakes.Shapes.Requests.Keys.First();
        _ = fakes.Shapes.DriftedGeometry.Add(moved);

        GanttRefreshOutcome second = fakes.BuildOrchestratorWithDeltaCache(cache).Refresh(RefreshFakes.DefaultContext);

        Assert.True(second.Succeeded, "refused: " + second.Refusal + " " + second.Message);
        Assert.Equal(writesAfterFirst, fakes.Shapes.ShapeCalls.Count);
        Assert.Equal(checksAfterFirst, fakes.Shapes.GeometryMatchChecks);
    }

    // C2 pinning tests (file-health Continuation 2): these lock the refusal-message
    // mapping and the validation-reporting projection BEFORE the verbatim extraction,
    // so the move is proven behaviour-preserving rather than merely compiling.

    /// <summary>R1: every config-read refusal arm names its remedy.</summary>
    [Theory]
    [InlineData(ConfigReadRefusalReason.NoActiveWorkbook, "no active workbook")]
    [InlineData(ConfigReadRefusalReason.ConfigSheetMissing, "Run Fix to rebuild")]
    [InlineData(ConfigReadRefusalReason.TableMissing, "missing a catalogue table")]
    [InlineData(ConfigReadRefusalReason.HeaderMismatch, "have been edited")]
    [InlineData(ConfigReadRefusalReason.RowCountMismatch, "wrong number of catalogue rows")]
    [InlineData(ConfigReadRefusalReason.CatalogueMismatch, "does not match this version")]
    [InlineData(ConfigReadRefusalReason.CatalogueHashMismatch, "earlier version")]
    [InlineData(ConfigReadRefusalReason.ValueOutOfRange, "not valid. Run Fix")]
    [InlineData(ConfigReadRefusalReason.BadColourFormat, "not in the required format")]
    [InlineData((ConfigReadRefusalReason)999, "could not be read from the hidden configuration sheet")]
    public void Every_config_read_refusal_names_its_remedy(ConfigReadRefusalReason refusal, string remedy)
    {
        RefreshFakes fakes = new()
        {
            Rows = ValidRows(),
            ConfigReadRefused = true,
            ConfigRefusal = refusal,
        };

        GanttRefreshOutcome outcome = fakes.BuildOrchestrator().Refresh(RefreshFakes.DefaultContext);

        Assert.Equal(GanttRefreshRefusal.ConfigurationUnreadable, outcome.Refusal);
        Assert.Contains(remedy, outcome.Message, StringComparison.Ordinal);
    }

    /// <summary>R2: every table-read refusal arm maps to its enum and message.</summary>
    [Theory]
    [InlineData(GanttTableReadRefusalReason.NoActiveWorkbook, GanttRefreshRefusal.NoActiveWorkbook, "no active workbook")]
    [InlineData(GanttTableReadRefusalReason.TableMissing, GanttRefreshRefusal.TableMissing, "was not found on the active sheet")]
    [InlineData(GanttTableReadRefusalReason.TableUnreadable, GanttRefreshRefusal.TableMissing, "columns do not match")]
    [InlineData(GanttTableReadRefusalReason.DateSystemUnsupported, GanttRefreshRefusal.TableMissing, "1904")]
    [InlineData((GanttTableReadRefusalReason)999, GanttRefreshRefusal.TableMissing, "could not be read")]
    public void Every_table_read_refusal_maps_to_its_message(
        GanttTableReadRefusalReason refusal,
        GanttRefreshRefusal expected,
        string messagePart)
    {
        RefreshFakes fakes = new()
        {
            TableReadRefused = true,
            FirstReadRefusal = refusal,
        };

        GanttRefreshOutcome outcome = fakes.BuildOrchestrator().Refresh(RefreshFakes.DefaultContext);

        Assert.Equal(expected, outcome.Refusal);
        Assert.Contains(messagePart, outcome.Message, StringComparison.Ordinal);
    }

    /// <summary>R3a: a long refusal message is truncated to 160 chars plus an ellipsis in the trace.</summary>
    [Fact]
    public void A_long_refusal_message_is_truncated_in_the_trace()
    {
        RefreshFakes fakes = RowsFakes();
        fakes.FactoryRefused = true;
        fakes.FactoryRefusalMessage = new string('x', 200);
        List<string> trace = [];

        GanttRefreshOutcome outcome = fakes
            .BuildOrchestratorWithDeltaCache(new ShapeDeltaCache(), trace: trace.Add)
            .Refresh(RefreshFakes.DefaultContext);

        Assert.Equal(GanttRefreshRefusal.SceneRequestRefused, outcome.Refusal);
        Assert.Contains(
            trace,
            line => line.Contains(new string('x', 160) + "...", StringComparison.Ordinal));
    }

    /// <summary>R3b: a refusal message carrying a newline is flattened in the trace.</summary>
    [Fact]
    public void A_refusal_message_with_a_newline_is_flattened_in_the_trace()
    {
        RefreshFakes fakes = RowsFakes();
        fakes.FactoryRefused = true;
        fakes.FactoryRefusalMessage = "first line\nsecond line";
        List<string> trace = [];

        GanttRefreshOutcome outcome = fakes
            .BuildOrchestratorWithDeltaCache(new ShapeDeltaCache(), trace: trace.Add)
            .Refresh(RefreshFakes.DefaultContext);

        Assert.Equal(GanttRefreshRefusal.SceneRequestRefused, outcome.Refusal);
        Assert.DoesNotContain(trace, line => line.Contains('\n', StringComparison.Ordinal) || line.Contains('\r', StringComparison.Ordinal));
        Assert.Contains(
            trace,
            line => line.Contains("first line second line", StringComparison.Ordinal));
    }

    /// <summary>R3c: a whitespace-only refusal message traces as <c>none</c> but stays verbatim on the outcome.</summary>
    [Fact]
    public void A_whitespace_refusal_message_traces_as_none_but_stays_verbatim()
    {
        RefreshFakes fakes = RowsFakes();
        fakes.FactoryRefused = true;
        fakes.FactoryRefusalMessage = "   ";
        List<string> trace = [];

        GanttRefreshOutcome outcome = fakes
            .BuildOrchestratorWithDeltaCache(new ShapeDeltaCache(), trace: trace.Add)
            .Refresh(RefreshFakes.DefaultContext);

        Assert.Equal(GanttRefreshRefusal.SceneRequestRefused, outcome.Refusal);
        Assert.Equal("   ", outcome.Message);
        Assert.Contains(
            trace,
            line => line.Contains("message=none", StringComparison.Ordinal));
    }

    /// <summary>R4: a plain refusal writes its exact trace line.</summary>
    [Fact]
    public void A_plain_refusal_traces_its_exact_line()
    {
        RefreshFakes fakes = new() { TableReadRefused = true };
        List<string> trace = [];

        GanttRefreshOutcome outcome = fakes
            .BuildOrchestratorWithDeltaCache(new ShapeDeltaCache(), trace: trace.Add)
            .Refresh(RefreshFakes.DefaultContext);

        Assert.Equal(GanttRefreshRefusal.TableMissing, outcome.Refusal);
        Assert.Contains(
            "gantt.refresh refusal=TableMissing message=The Gantt table was not found on the active sheet.",
            trace);
    }

    /// <summary>V1: a row-level error projects to exactly one whole-row target and no cell targets.</summary>
    [Fact]
    public void A_row_level_error_projects_to_one_whole_row_target()
    {
        RefreshFakes fakes = new()
        {
            Rows =
            [
                Row(1, string.Empty, "As-Planned Activity", "Design", new DateOnly(2024, 1, 8), new DateOnly(2024, 1, 19)),
            ],
        };

        GanttRefreshOutcome outcome = fakes.BuildOrchestrator().Refresh(RefreshFakes.DefaultContext);

        Assert.True(outcome.Succeeded, "refusal=" + outcome.Refusal);
        IReadOnlyList<HighlightTarget> reported = Assert.Single(fakes.HighlightReconciliations);
        HighlightTarget target = Assert.Single(reported);
        Assert.Equal(1, target.Row);
        Assert.Null(target.Column);
        Assert.Equal(GanttValidationSeverity.Error, target.Severity);
    }

    /// <summary>V2: the validation trace line names the issue, its severity and its field.</summary>
    [Fact]
    public void The_validation_trace_line_names_the_issue()
    {
        RefreshFakes fakes = new()
        {
            Rows =
            [
                Row(
                    rowNumber: 1,
                    id: null,
                    type: "As-Planned Activity",
                    description: "Weekend",
                    start: new DateOnly(2026, 4, 18),
                    finish: new DateOnly(2026, 4, 19)),
            ],
            Settings = new Dictionary<string, string>(StringComparer.Ordinal)
            {
                [GanttDurationModes.SettingKey] = nameof(GanttDurationMode.WorkingDays),
            },
        };
        List<string> trace = [];

        GanttRefreshOutcome outcome = fakes
            .BuildOrchestratorWithDeltaCache(new ShapeDeltaCache(), trace: trace.Add)
            .Refresh(RefreshFakes.DefaultContext);

        Assert.True(outcome.Succeeded, "refusal=" + outcome.Refusal + " msg=" + outcome.Message);
        Assert.Contains(
            trace,
            line => line.Contains(
                "gantt.validation issues=1 targets=1 [row=1 code=" + GanttValidationCodes.DurationNoWorkingDays + " sev=Warning field=Duration]",
                StringComparison.Ordinal));
    }

    /// <summary>V3: the validation trace summary is bounded to twelve issues plus a remainder count.</summary>
    [Fact]
    public void The_validation_trace_summary_is_bounded_to_twelve_issues()
    {
        List<GanttRowDto> rows = [];
        for (int row = 1; row <= 13; row++)
        {
            // Successive weekends: each span still contains no working day, but the
            // rows do not share one lane anchor (identical dates refuse the scene build).
            DateOnly start = new DateOnly(2026, 4, 18).AddDays(7 * (row - 1));
            rows.Add(Row(
                rowNumber: row,
                id: null,
                type: "As-Planned Activity",
                description: "Weekend " + row,
                start: start,
                finish: start.AddDays(1)));
        }

        RefreshFakes fakes = new()
        {
            Rows = rows,
            Settings = new Dictionary<string, string>(StringComparer.Ordinal)
            {
                [GanttDurationModes.SettingKey] = nameof(GanttDurationMode.WorkingDays),
            },
        };
        List<string> trace = [];

        GanttRefreshOutcome outcome = fakes
            .BuildOrchestratorWithDeltaCache(new ShapeDeltaCache(), trace: trace.Add)
            .Refresh(RefreshFakes.DefaultContext);

        // The trace line is emitted by the validation pass, before the scene build,
        // so it is asserted without requiring the downstream scene to compose.
        Assert.Equal(13, outcome.ValidationIssues.Count);
        Assert.Contains(
            trace,
            line => line.Contains("issues=13", StringComparison.Ordinal)
                && line.Contains("+1 more", StringComparison.Ordinal));
    }

    /// <summary>V4: the highlight reconciliation receives the pass's chart.</summary>
    [Fact]
    public void The_highlight_reconciliation_receives_the_pass_chart()
    {
        RefreshFakes fakes = RowsFakes();
        GanttChartRef chart = new(GanttChartId.New(), "Gantt Data (2)", "tblGanttData_2");

        GanttRefreshOutcome outcome = fakes.BuildOrchestrator().Refresh(ChartContext.Create(chart));

        Assert.True(outcome.Succeeded, "refusal=" + outcome.Refusal + " msg=" + outcome.Message);
        Assert.Equal(chart, fakes.LastHighlightChart);
    }

}
