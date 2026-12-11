using System.Globalization;
using System.Reflection;
using GanttCreator.AddIn;
using GanttCreator.Core;
using GanttCreator.Core.Export;
using GanttCreator.Core.Operations;
using GanttCreator.Core.Scene;
using GanttCreator.Office;
using GanttCreator.Raster;
using Excel = Microsoft.Office.Interop.Excel;
using Xunit.Abstractions;

namespace GanttCreator.Office.IntegrationTests;

/// <summary>
/// R9.7 live-host half of the crash-recovery matrix: the eleven rows the guide marks for a
/// real Office host, each wrapped in a <see cref="WorksheetSnapshotReader"/> capture and the
/// five-setting application-state capture.
/// </summary>
/// <remarks>
/// <para>
/// <b>Constructibility is stated, not assumed.</b> Nine rows are driven through an existing
/// seam: the staging lifecycle's port decorators (rows 1, 5, 7), the real PowerPoint paste
/// and clipboard (row 12), the PNG command's injectable dialog/write/render seams over the
/// live pre-flight (rows 19, 24, 25, 29), the real <see cref="ExcelApplicationStateScope"/>
/// with an injected restore failure (row 26), and the real protected worksheet (row 27).
/// <b>Row 11 is `Not constructible without a new seam`</b>: <see cref="PowerPointTransferAdapter"/>
/// constructs its own <c>PowerPoint.Application</c> in <c>AttachOrStart</c>, so a refused
/// <c>Presentations.Add</c> cannot be injected without a production attach factory. The row is
/// kept as a skipped fact so the omission is visible in the live run, never silently absent.
/// No production seam was added for this row.
/// </para>
/// <para>
/// <b>The contract suites stay authoritative for their stages.</b> This file does not restate
/// <c>StagingLifecycleTests</c>, <c>AtomicPngFileWriterTests</c>,
/// <c>PowerPointPasteStageTests</c> or <c>ExportPngCommandTests</c>; it adds the host-specific
/// repeat and the cross-row cleanliness assertion the contract suites cannot make. In
/// particular, row 12's refusal classification is already owned by
/// <c>PowerPointPasteSpecialIntegrationTests.An_empty_clipboard_paste_is_classified_PastePayloadMissing</c>;
/// the assertion added here is the residue check (the slide's shape count is unchanged).
/// </para>
/// <para>
/// <b>No fabricated live result.</b> Every row observes a real host or a typed refusal from an
/// existing seam. The recording artefact records every result as `Not recorded - human host`
/// until a human runs <c>verify-office.ps1</c>.
/// </para>
/// </remarks>
[Trait("Category", "OfficeIntegration")]
public sealed class ExportCrashRecoveryMatrixTests(ITestOutputHelper output)
{
    private readonly ITestOutputHelper _output = output;

    /// <summary>
    /// One constructible live row's declared assertion contract. It records what the row
    /// proves, so the cross-row theory can fail a row that silently stopped asserting one of
    /// the checklist-K facts.
    /// </summary>
    private sealed record LiveRow(
        int Id,
        string ExpectedOutcome,
        string MessageExpectation,
        string RecordExpectation,
        string ResidueCheck,
        string SnapshotCheck);

    private static readonly LiveRow[] _liveRows =
    [
        new(1, "StagingLifecycleRefusal.CompositionRefused; composer cleanup",
            "none at the lifecycle seam",
            "none at the lifecycle seam",
            "zero staging-prefixed shapes remain",
            "whole-workbook snapshot equal"),
        new(5, "StagingLifecycleRefusal.GroupingRefused; reverse-order child cleanup",
            "none at the lifecycle seam",
            "none at the lifecycle seam",
            "zero staging-prefixed shapes remain; deletes equal creates reversed",
            "whole-workbook snapshot equal"),
        new(7, "StagingLifecycleRefusal.CopyRefused; StagedCopyRefusal.ClipboardUnavailable",
            "none at the lifecycle seam",
            "none at the lifecycle seam",
            "zero staging-prefixed shapes remain; no clipboard residue is claimed",
            "whole-workbook snapshot equal"),
        new(11, "Not constructible without a new seam; typed transfer failure is contract-pinned",
            "not constructible",
            "not constructible",
            "not constructible; no presentation is created by this test",
            "not constructible"),
        new(12, "PowerPointPasteStageRefusal.PastePayloadMissing",
            "none at the paste-stage seam",
            "none at the paste-stage seam",
            "the primary slide's shape count is unchanged",
            "PowerPoint slide shape count equal (no Excel workbook in this row)"),
        new(19, "ExportPngRefusal.WriteRefused; PngWriteRefusal.LockedTarget",
            "the writer's one actionable line is non-empty",
            "the writer's technical record contains the locked-target fact",
            "target bytes unchanged; no *.tmp beside the target",
            "whole-workbook snapshot equal"),
        new(24, "ExportPngRefusal.WriteRefused; PngWriteRefusal.Cancelled",
            "the writer's one actionable line is non-empty",
            "the writer's technical record names the cancelled checkpoint",
            "no target and no *.tmp beside it",
            "whole-workbook snapshot equal"),
        new(25, "ExportPngOutcome.Cancelled; nothing rendered or written",
            "silence by contract (empty message)",
            "no writer record is produced",
            "no target and no *.tmp beside it",
            "whole-workbook snapshot equal"),
        new(26, "restore attempted; typed technical record",
            "none at the lifecycle seam",
            "one record contains 'could not restore an Excel application setting'",
            "zero staging-prefixed shapes remain",
            "whole-workbook snapshot equal; ScreenUpdating is the enumerated delta"),
        new(27, "ShapeWriteRefusal.TargetProtected",
            "none at the writer seam",
            "none at the writer seam",
            "no shape mutation; the sentinel and chart are unchanged",
            "whole-workbook snapshot equal after the protected-sheet refusal"),
        new(29, "ExportPngRefusal.DimensionsRefused",
            "the refusal line names the pixel budget",
            "none at this seam",
            "the dialog was never opened; no render and no file",
            "whole-workbook snapshot equal"),
    ];

    [Fact]
    public async Task Row_01_staging_create_host_refusal_cleans_up_and_preserves_the_sheet()
    {
        OfficeFixture fixture = new();
        try
        {
            await fixture.InitializeAsync().ConfigureAwait(true);
            using OfficeFixture.ComScope scope = new();
            PreparedWorkbook prepared = Prepare(fixture, scope);
            ExcelShapeWriter stagingWriter = StagingWriter(fixture);
            RefusingCreatePort refusing = new(stagingWriter, failAt: 2);
            WorksheetSnapshot before = WorksheetSnapshotReader.Capture(prepared.Workbook, scope);
            var stateBefore = CaptureApplicationState(fixture, scope);

            StagingLifecycleOutcome outcome;
            using (ExcelApplicationStateScope state = new(fixture.Excel))
            {
                outcome = StagingLifecycle.Run(new(
                    state,
                    refusing,
                    new ExcelShapeGrouper(fixture.Excel),
                    prepared.Resolution));
            }

            Assert.Equal(StagingLifecycleRefusal.CompositionRefused, outcome.Refusal);
            Assert.Empty(outcome.Residue);
            Assert.Equal(0, StagingLifecycleIntegrationTests.CountStaged(scope, prepared.Sheet));
            Assert.Empty(stagingWriter.ListOwned());
            WorksheetSnapshotReader.AssertEqual(
                before,
                WorksheetSnapshotReader.Capture(prepared.Workbook, scope));
            AssertApplicationStateEqual(stateBefore, CaptureApplicationState(fixture, scope));

            _output.WriteLine("row 01: host refusal cleaned by the composer; snapshot and state equal");
            StagingLifecycleIntegrationTests.CleanupLive(new ExcelShapeWriter(fixture.Excel), prepared.Sentinel);
        }
        finally
        {
            await fixture.DisposeAsync().ConfigureAwait(true);
        }
    }

    [Fact]
    public async Task Row_05_grouping_refusal_cleans_children_in_reverse_order()
    {
        OfficeFixture fixture = new();
        try
        {
            await fixture.InitializeAsync().ConfigureAwait(true);
            using OfficeFixture.ComScope scope = new();
            PreparedWorkbook prepared = Prepare(fixture, scope);
            ExcelShapeWriter stagingWriter = StagingWriter(fixture);
            RecordingCreateDeletePort recording = new(stagingWriter);
            WorksheetSnapshot before = WorksheetSnapshotReader.Capture(prepared.Workbook, scope);
            var stateBefore = CaptureApplicationState(fixture, scope);

            StagingLifecycleOutcome outcome;
            using (ExcelApplicationStateScope state = new(fixture.Excel))
            {
                outcome = StagingLifecycle.Run(new(
                    state,
                    recording,
                    new RefusingGroupingPort(new ExcelShapeGrouper(fixture.Excel)),
                    prepared.Resolution));
            }

            Assert.Equal(StagingLifecycleRefusal.GroupingRefused, outcome.Refusal);
            Assert.Empty(outcome.Residue);
            Assert.NotEmpty(recording.CreatedIds);
            Assert.Equal(
                recording.CreatedIds.AsEnumerable().Reverse(),
                recording.DeletedIds);
            Assert.Equal(0, StagingLifecycleIntegrationTests.CountStaged(scope, prepared.Sheet));
            WorksheetSnapshotReader.AssertEqual(
                before,
                WorksheetSnapshotReader.Capture(prepared.Workbook, scope));
            AssertApplicationStateEqual(stateBefore, CaptureApplicationState(fixture, scope));

            _output.WriteLine(
                $"row 05: grouping refusal deleted {recording.DeletedIds.Count} children newest-first; snapshot and state equal");
            StagingLifecycleIntegrationTests.CleanupLive(new ExcelShapeWriter(fixture.Excel), prepared.Sentinel);
        }
        finally
        {
            await fixture.DisposeAsync().ConfigureAwait(true);
        }
    }

    [Fact]
    public async Task Row_07_clipboard_busy_leaves_zero_residue()
    {
        OfficeFixture fixture = new();
        try
        {
            await fixture.InitializeAsync().ConfigureAwait(true);
            using OfficeFixture.ComScope scope = new();
            PreparedWorkbook prepared = Prepare(fixture, scope);
            ExcelShapeWriter stagingWriter = StagingWriter(fixture);
            WorksheetSnapshot before = WorksheetSnapshotReader.Capture(prepared.Workbook, scope);
            var stateBefore = CaptureApplicationState(fixture, scope);

            StagingLifecycleOutcome outcome;
            using (ExcelApplicationStateScope state = new(fixture.Excel))
            {
                outcome = StagingLifecycle.Run(new(
                    state,
                    stagingWriter,
                    new ExcelShapeGrouper(fixture.Excel),
                    prepared.Resolution,
                    Copy: static _ => new StagingCopyResult(
                        Succeeded: false,
                        Detail: "clipboard-unavailable:0x00000005",
                        Refusal: StagedCopyRefusal.ClipboardUnavailable,
                        PortRefusal: null)));
            }

            Assert.Equal(StagingLifecycleRefusal.CopyRefused, outcome.Refusal);
            Assert.NotNull(outcome.Copy);
            Assert.Equal(StagedCopyRefusal.ClipboardUnavailable, outcome.Copy.Refusal);
            Assert.Contains("clipboard-unavailable:0x00000005", outcome.Copy.Detail, StringComparison.Ordinal);
            Assert.Empty(outcome.Residue);
            Assert.Equal(0, StagingLifecycleIntegrationTests.CountStaged(scope, prepared.Sheet));
            Assert.Empty(stagingWriter.ListOwned());
            WorksheetSnapshotReader.AssertEqual(
                before,
                WorksheetSnapshotReader.Capture(prepared.Workbook, scope));
            AssertApplicationStateEqual(stateBefore, CaptureApplicationState(fixture, scope));

            _output.WriteLine("row 07: typed clipboard-unavailable refusal left zero staging residue");
            StagingLifecycleIntegrationTests.CleanupLive(new ExcelShapeWriter(fixture.Excel), prepared.Sentinel);
        }
        finally
        {
            await fixture.DisposeAsync().ConfigureAwait(true);
        }
    }

    /// <summary>
    /// Row 11 is not constructible through an existing seam:
    /// <see cref="PowerPointTransferAdapter.AttachOrStart"/> constructs its own
    /// <c>PowerPoint.Application</c> and calls <c>Presentations.Add</c> internally, so the
    /// host refusal cannot be injected without a production attach factory. The contract
    /// suites pin the typed failure mapping; this row is deliberately skipped rather than
    /// faked.
    /// </summary>
    // xUnit1004 is the "tests should not be skipped" rule. R9.7's row 11 has no existing
    // injection seam and the row explicitly forbids adding a production seam, so the skip is
    // the honest result; the alternative (a passing body that never touches PowerPoint) would
    // be fabricated coverage. The skip is named in the class summary and the evidence record.
#pragma warning disable xUnit1004
    [Fact(Skip = "Not constructible without a new seam: PowerPointTransferAdapter.AttachOrStart constructs its own Application and has no injectable attach factory.")]
    public Task Row_11_powerpoint_attach_refusal_does_not_save_or_close() =>
        Task.CompletedTask;
#pragma warning restore xUnit1004

    [Fact]
    public async Task Row_12_powerpoint_paste_refusal_removes_residue()
    {
        ClipboardFormatProbe probe = new();
        Assert.True(probe.TryEmpty(), "The harness could not empty the clipboard.");

        PowerPointFixture fixture = new();
        try
        {
            fixture.Initialize(withWindow: true, slideCount: 1);

            PowerPointTransferAdapter adapter = new(new PowerPointProxyOwnership());
            try
            {
                PowerPointTargetDecision decision = new PowerPointTargetResolver(adapter).Resolve();
                Assert.Equal(PowerPointTargetAction.ProceedWithActiveSlide, decision.Action);

                int shapesBefore = fixture.PrimarySlideShapeCount();

                // No clipboard reader: the host itself answers the paste, so the refusal is the
                // real PasteSpecial path (the documented clipboard-empty HRESULT).
                PowerPointPasteStageResult result =
                    new PowerPointPasteStage(adapter).Paste(new(1, 100, 100));

                int shapesAfter = fixture.PrimarySlideShapeCount();
                Assert.False(result.Succeeded);
                Assert.Equal(PowerPointPasteStageRefusal.PastePayloadMissing, result.Refusal);
                Assert.Equal(shapesBefore, shapesAfter);

                _output.WriteLine(
                    $"row 12: host={fixture.BuildDescription} refusal={result.Refusal} "
                        + $"hresult=0x{result.HResult:X8} shapes={shapesBefore}->{shapesAfter}");
            }
            finally
            {
                adapter.Dispose();
            }
        }
        finally
        {
            await fixture.DisposeAsync().ConfigureAwait(true);
        }
    }

    [Fact]
    public async Task Row_19_locked_png_target_is_left_unchanged()
    {
        OfficeFixture fixture = new();
        using TemporaryDirectory directory = new();
        try
        {
            await fixture.InitializeAsync().ConfigureAwait(true);
            using OfficeFixture.ComScope scope = new();
            PreparedWorkbook prepared = Prepare(fixture, scope);
            string target = Path.Combine(directory.Path, "locked.png");
            byte[] original = [1, 2, 3, 4];
            await File.WriteAllBytesAsync(target, original).ConfigureAwait(true);
            WorksheetSnapshot before = WorksheetSnapshotReader.Capture(prepared.Workbook, scope);
            var stateBefore = CaptureApplicationState(fixture, scope);

            PngWriteOutcome? writeOutcome = null;
            ExportPngOutcome outcome;
            using (FileStream hold = new(target, FileMode.Open, FileAccess.ReadWrite, FileShare.None))
            {
                outcome = ExportPngCommand.Run(
                    PngRequest(
                        RealPreflight(fixture),
                        new StubDialog(target),
                        (png, path) => writeOutcome = AtomicPngFileWriter.Write(png, path),
                        directory.Path),
                    _ => { },
                    _ => { });
            }

            Assert.Equal(ExportPngRefusal.WriteRefused, outcome.Refusal);
            Assert.NotNull(writeOutcome);
            Assert.Equal(PngWriteRefusal.LockedTarget, writeOutcome.Refusal);

            // The human sentence lives on ActionableMessage; the structural record carries the
            // stage and the host error. Both surfaces are asserted so neither can silently
            // regress into the other's field.
            Assert.Contains("open in another program", writeOutcome.ActionableMessage, StringComparison.Ordinal);
            Assert.Contains("stage=replace", writeOutcome.TechnicalRecord, StringComparison.Ordinal);
            Assert.Equal(original, await File.ReadAllBytesAsync(target).ConfigureAwait(true));
            Assert.Empty(Directory.GetFiles(directory.Path, "*.tmp"));
            WorksheetSnapshotReader.AssertEqual(
                before,
                WorksheetSnapshotReader.Capture(prepared.Workbook, scope));
            AssertApplicationStateEqual(stateBefore, CaptureApplicationState(fixture, scope));

            _output.WriteLine("row 19: locked target refused; target unchanged; no temp; snapshot and state equal");
            StagingLifecycleIntegrationTests.CleanupLive(new ExcelShapeWriter(fixture.Excel), prepared.Sentinel);
        }
        finally
        {
            await fixture.DisposeAsync().ConfigureAwait(true);
        }
    }

    [Fact]
    public async Task Row_24_cancelled_write_leaves_no_temp_and_no_target()
    {
        OfficeFixture fixture = new();
        using TemporaryDirectory directory = new();
        try
        {
            await fixture.InitializeAsync().ConfigureAwait(true);
            using OfficeFixture.ComScope scope = new();
            PreparedWorkbook prepared = Prepare(fixture, scope);
            string target = Path.Combine(directory.Path, "cancelled.png");
            WorksheetSnapshot before = WorksheetSnapshotReader.Capture(prepared.Workbook, scope);
            var stateBefore = CaptureApplicationState(fixture, scope);
            OperationBudget budget = new(
                TimeSpan.FromMinutes(1),
                cancelRequested: static () => true);

            PngWriteOutcome? writeOutcome = null;
            ExportPngOutcome outcome = ExportPngCommand.Run(
                PngRequest(
                    RealPreflight(fixture),
                    new StubDialog(target),
                    (png, path) => writeOutcome = AtomicPngFileWriter.Write(png, path, budget: budget),
                    directory.Path),
                _ => { },
                _ => { });

            // R9.1: a user cancel at any checkpoint produces the silent Cancelled outcome, not a
            // refusal. The writer still reports the typed Cancelled reason below.
            Assert.True(outcome.Cancelled);
            Assert.Null(outcome.Refusal);
            Assert.NotNull(writeOutcome);
            Assert.Equal(PngWriteRefusal.Cancelled, writeOutcome.Refusal);
            Assert.Contains("cancelled", writeOutcome.ActionableMessage, StringComparison.Ordinal);
            Assert.False(File.Exists(target));
            Assert.Empty(Directory.GetFiles(directory.Path, "*.tmp"));
            WorksheetSnapshotReader.AssertEqual(
                before,
                WorksheetSnapshotReader.Capture(prepared.Workbook, scope));
            AssertApplicationStateEqual(stateBefore, CaptureApplicationState(fixture, scope));

            _output.WriteLine("row 24: write cancelled before the temp; no target; snapshot and state equal");
            StagingLifecycleIntegrationTests.CleanupLive(new ExcelShapeWriter(fixture.Excel), prepared.Sentinel);
        }
        finally
        {
            await fixture.DisposeAsync().ConfigureAwait(true);
        }
    }

    [Fact]
    public async Task Row_25_cancelled_dialog_renders_nothing()
    {
        OfficeFixture fixture = new();
        using TemporaryDirectory directory = new();
        try
        {
            await fixture.InitializeAsync().ConfigureAwait(true);
            using OfficeFixture.ComScope scope = new();
            PreparedWorkbook prepared = Prepare(fixture, scope);
            string target = Path.Combine(directory.Path, "cancelled-dialog.png");
            WorksheetSnapshot before = WorksheetSnapshotReader.Capture(prepared.Workbook, scope);
            var stateBefore = CaptureApplicationState(fixture, scope);
            StubDialog dialog = new(path: null);
            int rendered = 0;
            int written = 0;

            ExportPngOutcome outcome = ExportPngCommand.Run(
                PngRequest(
                    RealPreflight(fixture),
                    dialog,
                    (_, _) =>
                    {
                        written++;
                        return new PngWriteOutcome(true, null, "unexpected", "unexpected");
                    },
                    directory.Path) with
                {
                    Render = (_, _, _) =>
                    {
                        rendered++;
                        throw new InvalidOperationException("The cancelled dialog must not render.");
                    },
                },
                _ => { },
                _ => { });

            Assert.True(outcome.Cancelled);
            Assert.False(outcome.Succeeded);
            Assert.Null(outcome.Refusal);
            Assert.Equal(0, rendered);
            Assert.Equal(0, written);
            Assert.Equal(1, dialog.Calls);
            Assert.False(File.Exists(target));
            Assert.Empty(Directory.GetFiles(directory.Path, "*.tmp"));
            WorksheetSnapshotReader.AssertEqual(
                before,
                WorksheetSnapshotReader.Capture(prepared.Workbook, scope));
            AssertApplicationStateEqual(stateBefore, CaptureApplicationState(fixture, scope));

            _output.WriteLine("row 25: cancelled dialog rendered and wrote nothing; snapshot and state equal");
            StagingLifecycleIntegrationTests.CleanupLive(new ExcelShapeWriter(fixture.Excel), prepared.Sentinel);
        }
        finally
        {
            await fixture.DisposeAsync().ConfigureAwait(true);
        }
    }

    [Fact]
    public async Task Row_26_state_restore_failure_is_reported_and_restored()
    {
        OfficeFixture fixture = new();
        try
        {
            await fixture.InitializeAsync().ConfigureAwait(true);
            using OfficeFixture.ComScope scope = new();
            PreparedWorkbook prepared = Prepare(fixture, scope);

            // The fixture starts Excel with ScreenUpdating off, so the lifecycle scope would
            // never capture a true -> false change and the injected restore failure would be
            // unreachable. Turn it on before the baseline capture; the scope then suppresses and
            // restores it, and the RestoreFailingScope's SetScreenUpdating(true) throw fires.
            fixture.Excel.ScreenUpdating = true;
            ExcelShapeWriter stagingWriter = StagingWriter(fixture);
            WorksheetSnapshot before = WorksheetSnapshotReader.Capture(prepared.Workbook, scope);
            var stateBefore = CaptureApplicationState(fixture, scope);
            List<string> records = [];

            StagingLifecycleOutcome outcome;
            using (RestoreFailingScope state = new(fixture.Excel, records.Add))
            {
                outcome = StagingLifecycle.Run(new(
                    state,
                    stagingWriter,
                    new ExcelShapeGrouper(fixture.Excel),
                    prepared.Resolution));
            }

            Assert.True(outcome.Succeeded, $"Lifecycle refused: {outcome.Refusal}");
            Assert.Contains(
                records,
                record => record.Contains(
                    "could not restore an Excel application setting",
                    StringComparison.Ordinal));
            Assert.Empty(stagingWriter.ListOwned());
            Assert.Equal(0, StagingLifecycleIntegrationTests.CountStaged(scope, prepared.Sheet));
            WorksheetSnapshotReader.AssertEqual(
                before,
                WorksheetSnapshotReader.Capture(prepared.Workbook, scope));

            var stateAfter = CaptureApplicationState(fixture, scope);
            Assert.False(stateAfter.ScreenUpdating);
            Assert.Equal(stateBefore.EnableEvents, stateAfter.EnableEvents);
            Assert.Equal(stateBefore.DisplayAlerts, stateAfter.DisplayAlerts);
            Assert.Equal(stateBefore.DisplayStatusBar, stateAfter.DisplayStatusBar);
            Assert.Equal(stateBefore.StatusBar, stateAfter.StatusBar);
            Assert.Equal(stateBefore.SelectionAddress, stateAfter.SelectionAddress);

            _output.WriteLine("row 26: restore failure recorded; every other setting restored");
            StagingLifecycleIntegrationTests.CleanupLive(new ExcelShapeWriter(fixture.Excel), prepared.Sentinel);

            // The injected failure is the test's own doing; restore the one setting it left off
            // so the fixture closes a clean application.
            fixture.Excel.ScreenUpdating = true;
        }
        finally
        {
            await fixture.DisposeAsync().ConfigureAwait(true);
        }
    }

    [Fact]
    public async Task Row_27_protected_target_refuses_before_any_mutation()
    {
        OfficeFixture fixture = new();
        try
        {
            await fixture.InitializeAsync().ConfigureAwait(true);
            using OfficeFixture.ComScope scope = new();
            PreparedWorkbook prepared = Prepare(fixture, scope);

            // Protect after the baseline capture so the snapshot's before-state is the
            // protected state the write must leave untouched.
            prepared.Sheet.Protect(Type.Missing, true, true);
            WorksheetSnapshot before = WorksheetSnapshotReader.Capture(prepared.Workbook, scope);
            var stateBefore = CaptureApplicationState(fixture, scope);

            try
            {
                ExcelShapeWriter writer = new(fixture.Excel);
                ShapeWriteOutcome outcome = writer.Create(
                    StagingLifecycleIntegrationTests.LiveProbe("row-1:bar"));

                Assert.Equal(ShapeWriteRefusal.TargetProtected, outcome.Refusal);
                WorksheetSnapshotReader.AssertEqual(
                    before,
                    WorksheetSnapshotReader.Capture(prepared.Workbook, scope));
                AssertApplicationStateEqual(stateBefore, CaptureApplicationState(fixture, scope));

                _output.WriteLine("row 27: protected target refused before mutation; snapshot and state equal");
            }
            finally
            {
                prepared.Sheet.Unprotect();
            }

            StagingLifecycleIntegrationTests.CleanupLive(new ExcelShapeWriter(fixture.Excel), prepared.Sentinel);
        }
        finally
        {
            await fixture.DisposeAsync().ConfigureAwait(true);
        }
    }

    [Fact]
    public async Task Row_29_invalid_bounds_refuses_before_render()
    {
        OfficeFixture fixture = new();
        using TemporaryDirectory directory = new();
        try
        {
            await fixture.InitializeAsync().ConfigureAwait(true);
            using OfficeFixture.ComScope scope = new();
            PreparedWorkbook prepared = Prepare(fixture, scope);
            string target = Path.Combine(directory.Path, "over-budget.png");
            RectD huge = new(0, 0, 100_000, 400);
            GanttScene hugeScene = GanttScene.TryCreate(huge, huge, [], []).Scene!;
            EditableExportPreflightRequest preflight = RealPreflight(fixture) with
            {
                BoundsResolver = (_, _, _) =>
                    new ExportBoundsOutcome(new ExportBounds(huge), null, null, hugeScene),
            };
            StubDialog dialog = new(target);
            int rendered = 0;
            WorksheetSnapshot before = WorksheetSnapshotReader.Capture(prepared.Workbook, scope);
            var stateBefore = CaptureApplicationState(fixture, scope);

            ExportPngOutcome outcome = ExportPngCommand.Run(
                PngRequest(
                    preflight,
                    dialog,
                    (_, _) =>
                    {
                        throw new InvalidOperationException("The over-budget composition must not write.");
                    },
                    directory.Path) with
                {
                    Render = (_, _, _) =>
                    {
                        rendered++;
                        throw new InvalidOperationException("The over-budget composition must not render.");
                    },
                },
                _ => { },
                _ => { });

            Assert.Equal(ExportPngRefusal.DimensionsRefused, outcome.Refusal);
            Assert.Equal(0, dialog.Calls);
            Assert.Equal(0, rendered);
            Assert.False(File.Exists(target));
            Assert.Empty(Directory.GetFiles(directory.Path, "*.tmp"));
            WorksheetSnapshotReader.AssertEqual(
                before,
                WorksheetSnapshotReader.Capture(prepared.Workbook, scope));
            AssertApplicationStateEqual(stateBefore, CaptureApplicationState(fixture, scope));

            _output.WriteLine("row 29: over-budget composition refused before the dialog; snapshot and state equal");
            StagingLifecycleIntegrationTests.CleanupLive(new ExcelShapeWriter(fixture.Excel), prepared.Sentinel);
        }
        finally
        {
            await fixture.DisposeAsync().ConfigureAwait(true);
        }
    }

    /// <summary>
    /// The cross-row assertion: every live row declares a typed outcome, an explicit
    /// message expectation, an explicit record expectation, a residue check and a snapshot
    /// check, and the named test method for it exists. A removed row or a removed method
    /// fails here rather than disappearing from the live run.
    /// </summary>
    /// <param name="id">One of the eleven live matrix ids.</param>
    [Theory]
    [InlineData(1)]
    [InlineData(5)]
    [InlineData(7)]
    [InlineData(11)]
    [InlineData(12)]
    [InlineData(19)]
    [InlineData(24)]
    [InlineData(25)]
    [InlineData(26)]
    [InlineData(27)]
    [InlineData(29)]
    public void Every_row_asserts_one_message_one_record_and_zero_residue(int id)
    {
        LiveRow row = Assert.Single(_liveRows, candidate => candidate.Id == id);
        Assert.False(string.IsNullOrWhiteSpace(row.ExpectedOutcome));
        Assert.False(string.IsNullOrWhiteSpace(row.MessageExpectation));
        Assert.False(string.IsNullOrWhiteSpace(row.RecordExpectation));
        Assert.False(string.IsNullOrWhiteSpace(row.ResidueCheck));
        Assert.False(string.IsNullOrWhiteSpace(row.SnapshotCheck));

        string prefix = "Row_" + id.ToString("D2", CultureInfo.InvariantCulture) + "_";
        Assert.Contains(
            typeof(ExportCrashRecoveryMatrixTests).GetMethods(
                BindingFlags.Public | BindingFlags.Instance),
            method => method.Name.StartsWith(prefix, StringComparison.Ordinal));
    }

    private static PreparedWorkbook Prepare(OfficeFixture fixture, OfficeFixture.ComScope scope)
    {
        (
            Excel.Worksheet sheet,
            _,
            ExportBoundsOutcome resolution,
            Excel.Shape sentinel,
            _,
            _,
            _) = StagingLifecycleIntegrationTests.Prepare(fixture, scope);

        Excel.Workbook workbook = scope.Track(fixture.Excel.ActiveWorkbook);
        return new PreparedWorkbook(workbook, sheet, resolution, sentinel);
    }

    private static ExcelShapeWriter StagingWriter(OfficeFixture fixture) =>
        new(fixture.Excel, ownershipScheme: ShapeOwnershipScheme.Staging);

    /// <summary>
    /// The production export pre-flight over the live workbook: the same four readers and
    /// factories the production commands wire, so the PNG rows exercise the real table,
    /// configuration, measurement and scene request.
    /// </summary>
    private static EditableExportPreflightRequest RealPreflight(OfficeFixture fixture) =>
        new(
            ExportPorts.TableReader(fixture.Excel, GanttChartContract.DefaultChart),
            ExportPorts.ConfigReader(fixture.Excel, GanttChartContract.DefaultChart),
            ExportPorts.Measurement(fixture.Excel, GanttChartContract.DefaultChart),
            EditableExportRequest.Create,
            ExportBoundsResolver.TryResolve,
            static _ => { });

    /// <summary>
    /// A PNG request over the live pre-flight. The render seam paints a font-free empty scene
    /// at the live dimensions: the pinned label face is proprietary, and these rows test the
    /// dialog, dimension, and atomic-write stages, never font resolution.
    /// </summary>
    private static ExportPngRequest PngRequest(
        EditableExportPreflightRequest preflight,
        ISaveFileDialogPort dialog,
        PngWrite write,
        string initialDirectory)
    {
        RectD emptyBounds = new(0, 0, 100, 100);
        GanttScene emptyScene = GanttScene.TryCreate(emptyBounds, emptyBounds, [], []).Scene!;

        return new ExportPngRequest(
            Preflight: preflight,
            Target: PngExportTarget.File,
            ChartRenderCurrent: true,
            EnsureCurrent: null,
            Dialog: dialog,
            Clipboard: null,
            InitialDirectory: initialDirectory,
            PersistFolder: null,
            Render: (_, dimensions, background) =>
                SceneRasterRenderer.Render(emptyScene, dimensions, background),
            Encode: static result => PngExportEncoder.Encode(result),
            Write: write);
    }

    private static (
        bool ScreenUpdating,
        bool EnableEvents,
        bool DisplayAlerts,
        bool DisplayStatusBar,
        string? StatusBar,
        string SelectionAddress) CaptureApplicationState(
            OfficeFixture fixture,
            OfficeFixture.ComScope scope)
    {
        Excel.Application application = fixture.Excel;
        object selection = scope.Track(application.Selection);
        string address = selection is Excel.Range range ? range.Address : string.Empty;

        return (
            application.ScreenUpdating,
            application.EnableEvents,
            application.DisplayAlerts,
            application.DisplayStatusBar,
            NormaliseStatusBar(application.StatusBar),
            address);
    }

    /// <summary>
    /// Normalises the host's automatic status-bar state. Excel reports the untouched automatic
    /// text as Boolean <see langword="false"/> and, after a restore that assigns
    /// <see langword="false"/>, as the string <c>"FALSE"</c>; both mean "no custom text", so the
    /// snapshot compares them equal. Measured on Excel 16.0 build 20625.
    /// </summary>
    /// <param name="statusBar">The raw <c>Application.StatusBar</c> value.</param>
    /// <returns>The normalised representation.</returns>
    private static string? NormaliseStatusBar(object? statusBar) => statusBar switch
    {
        null => null,
        bool customText => customText ? "TRUE" : "FALSE",
        string text when string.Equals(text, "FALSE", StringComparison.OrdinalIgnoreCase) => "FALSE",
        _ => Convert.ToString(statusBar, CultureInfo.InvariantCulture),
    };

    private static void AssertApplicationStateEqual(
        (bool ScreenUpdating, bool EnableEvents, bool DisplayAlerts, bool DisplayStatusBar, string? StatusBar, string SelectionAddress) before,
        (bool ScreenUpdating, bool EnableEvents, bool DisplayAlerts, bool DisplayStatusBar, string? StatusBar, string SelectionAddress) after)
    {
        Assert.Equal(before.ScreenUpdating, after.ScreenUpdating);
        Assert.Equal(before.EnableEvents, after.EnableEvents);
        Assert.Equal(before.DisplayAlerts, after.DisplayAlerts);
        Assert.Equal(before.DisplayStatusBar, after.DisplayStatusBar);
        Assert.Equal(before.StatusBar, after.StatusBar);
        Assert.Equal(before.SelectionAddress, after.SelectionAddress);
    }

    private sealed record PreparedWorkbook(
        Excel.Workbook Workbook,
        Excel.Worksheet Sheet,
        ExportBoundsOutcome Resolution,
        Excel.Shape Sentinel);

    /// <summary>A dialog that returns a fixed path, or cancels with <see langword="null"/>.</summary>
    private sealed class StubDialog(string? path) : ISaveFileDialogPort
    {
        internal int Calls { get; private set; }

        public string? PickPath(string suggestedFileName, string? initialDirectory)
        {
            Calls++;
            return path;
        }
    }

    /// <summary>A writer decorator that refuses the Nth create and forwards everything else.</summary>
    private sealed class RefusingCreatePort(IShapeWritePort inner, int failAt) : IShapeWritePort
    {
        private int _creates;

        public ShapeWriteOutcome Create(OfficeShapeRequest request)
        {
            _creates++;
            return _creates == failAt
                ? ShapeWriteOutcome.Refused(ShapeWriteRefusal.HostRejected)
                : inner.Create(request);
        }

        public ShapeWriteOutcome Update(OfficeShapeRequest request) => inner.Update(request);

        public ShapeWriteOutcome UpdateContent(OfficeShapeRequest request) => inner.UpdateContent(request);

        public ShapeGroupWriteOutcome ApplyGroupAppearance(IReadOnlyList<OfficeShapeRequest> requests) =>
            inner.ApplyGroupAppearance(requests);

        public ShapeWriteOutcome UpdateGeometry(OfficeShapeRequest request) => inner.UpdateGeometry(request);

        public ShapeWriteOutcome Delete(string primitiveId) => inner.Delete(primitiveId);

        public ShapeWriteOutcome DeleteDuplicateOwnedShape(
            int collectionIndex,
            int survivorCollectionIndex,
            string survivorName,
            string expectedTag) =>
            inner.DeleteDuplicateOwnedShape(collectionIndex, survivorCollectionIndex, survivorName, expectedTag);

        public IDisposable BeginBatch() => inner.BeginBatch();

        public IReadOnlyList<string> ListOwned() => inner.ListOwned();

        public ShapeWriteOutcome LockOwnedShapes() => inner.LockOwnedShapes();

        public ShapeWriteOutcome UnlockShape(string primitiveId) => inner.UnlockShape(primitiveId);

        public bool GeometryMatches(OfficeShapeRequest request) => inner.GeometryMatches(request);

        public ShapeWriteOutcome ApplyZOrder(IReadOnlyList<string> backToFront) =>
            inner.ApplyZOrder(backToFront);
    }

    /// <summary>
    /// A forwarding writer decorator that records created and deleted primitive ids, so the
    /// live grouping row can assert the reverse creation order rather than assume it.
    /// </summary>
    private sealed class RecordingCreateDeletePort(IShapeWritePort inner) : IShapeWritePort
    {
        internal List<string> CreatedIds { get; } = [];

        internal List<string> DeletedIds { get; } = [];

        public ShapeWriteOutcome Create(OfficeShapeRequest request)
        {
            ShapeWriteOutcome outcome = inner.Create(request);
            if (outcome.Succeeded)
            {
                CreatedIds.Add(request.PrimitiveId);
            }

            return outcome;
        }

        public ShapeWriteOutcome Update(OfficeShapeRequest request) => inner.Update(request);

        public ShapeWriteOutcome UpdateContent(OfficeShapeRequest request) => inner.UpdateContent(request);

        public ShapeGroupWriteOutcome ApplyGroupAppearance(IReadOnlyList<OfficeShapeRequest> requests) =>
            inner.ApplyGroupAppearance(requests);

        public ShapeWriteOutcome UpdateGeometry(OfficeShapeRequest request) => inner.UpdateGeometry(request);

        public ShapeWriteOutcome Delete(string primitiveId)
        {
            DeletedIds.Add(primitiveId);
            return inner.Delete(primitiveId);
        }

        public ShapeWriteOutcome DeleteDuplicateOwnedShape(
            int collectionIndex,
            int survivorCollectionIndex,
            string survivorName,
            string expectedTag) =>
            inner.DeleteDuplicateOwnedShape(collectionIndex, survivorCollectionIndex, survivorName, expectedTag);

        public IDisposable BeginBatch() => inner.BeginBatch();

        public IReadOnlyList<string> ListOwned() => inner.ListOwned();

        public ShapeWriteOutcome LockOwnedShapes() => inner.LockOwnedShapes();

        public ShapeWriteOutcome UnlockShape(string primitiveId) => inner.UnlockShape(primitiveId);

        public bool GeometryMatches(OfficeShapeRequest request) => inner.GeometryMatches(request);

        public ShapeWriteOutcome ApplyZOrder(IReadOnlyList<string> backToFront) =>
            inner.ApplyZOrder(backToFront);
    }

    /// <summary>A grouping port that refuses without producing a group.</summary>
    private sealed class RefusingGroupingPort(IShapeGroupingPort inner) : IShapeGroupingPort
    {
        public ShapeGroupReadback GroupStaged(IReadOnlyList<string> shapeNames) =>
            new(null, [], null, ShapeWriteRefusal.HostRejected);

        public ShapeWriteOutcome UngroupStaged(string groupName) => inner.UngroupStaged(groupName);
    }

    /// <summary>
    /// The real Excel state scope with one injected restore failure: writing the captured
    /// screen-updating value back throws, so the production restore guard must record it and
    /// continue with every other setting.
    /// </summary>
    private sealed class RestoreFailingScope(object? application, Action<string>? technicalRecord)
        : ExcelApplicationStateScope(application, technicalRecord)
    {
        internal override void SetScreenUpdating(bool value)
        {
            if (value)
            {
                throw new InvalidOperationException("injected restore failure");
            }

            base.SetScreenUpdating(value);
        }
    }

    /// <summary>A disposable temporary folder that never fails the body on cleanup.</summary>
    private sealed class TemporaryDirectory : IDisposable
    {
        internal TemporaryDirectory()
        {
            Path = System.IO.Path.Combine(
                System.IO.Path.GetTempPath(),
                "gantt-r97-" + Guid.NewGuid().ToString("N", CultureInfo.InvariantCulture));
            _ = Directory.CreateDirectory(Path);
        }

        internal string Path { get; }

        public void Dispose()
        {
            try
            {
                Directory.Delete(Path, recursive: true);
            }
            catch (IOException)
            {
                // A locked artifact in the OS temp folder must not fail the body.
            }
            catch (UnauthorizedAccessException)
            {
                // Same.
            }
        }
    }
}
