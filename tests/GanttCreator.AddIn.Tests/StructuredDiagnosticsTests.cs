using System.Runtime.InteropServices;
using GanttCreator.Core;
using GanttCreator.Core.ConfigIntegrity;
using GanttCreator.Core.Logging;
using GanttCreator.Core.Scene;
using GanttCreator.Office;
using GanttCreator.Raster;
using Moq;

// CA2201: the probe-failure test constructs a COMException because that is the
// host exception type the build read can raise.
#pragma warning disable CA2201

// CA2000: the fake log is disposed by AddInHost.AutoClose, which the tests
// exercise; the analyzer cannot see the ownership transfer through the delegate.
#pragma warning disable CA2000

namespace GanttCreator.AddIn.Tests;

/// <summary>
/// R9.2 acceptance pins: one structured record per failure, with a fixed field
/// order and no free text, against a real <see cref="RollingLog"/> file; stage
/// scopes that survive the <c>using</c> unwind; the Office build; rotation; and
/// the failure-proof guards.
/// </summary>
/// <remarks>
/// The Office build is session-scoped static state, so this class and the host
/// tests that exercise the probe share one non-parallel collection.
/// </remarks>
[Collection("OfficeBuildInfo")]
public sealed class StructuredDiagnosticsTests
{
    private const string CommandName = "btnTest";

    private static readonly DateTimeOffset _fixedNow =
        new(2026, 12, 10, 9, 0, 0, 0, TimeSpan.Zero);

    [Fact]
    public void A_real_record_contains_the_fixed_fields_in_order()
    {
        using Fixture fixture = new();
        OfficeBuildInfo.Reset();

        fixture.Boundary.Run(CommandName, () => throw new InvalidOperationException("simulated"));

        string body = fixture.SingleRecordBody();
        string payload = body["CommandError: ".Length..];
        string[] keys = payload
            .Split(' ', StringSplitOptions.RemoveEmptyEntries)
            .Select(token => token[..token.IndexOf('=', StringComparison.Ordinal)])
            .ToArray();
        Assert.Equal(
            ["op", "command", "stage", "excel-version", "excel-build", "exception", "hresult"],
            keys);
        Assert.DoesNotContain("detail=", body, StringComparison.Ordinal);
    }

    [Fact]
    public void A_real_record_does_not_contain_a_schedule_description_or_date()
    {
        using Fixture fixture = new();

        fixture.Boundary.Run(
            CommandName,
            () => throw new InvalidOperationException(
                "Description 'Pour foundation' start 2026-03-15"));

        string text = fixture.RecordText();
        Assert.DoesNotContain("Pour foundation", text, StringComparison.Ordinal);
        Assert.DoesNotContain("2026-03-15", text, StringComparison.Ordinal);
        Assert.Contains(
            "exception=System.InvalidOperationException",
            text,
            StringComparison.Ordinal);
    }

    [Fact]
    public void The_user_message_and_the_record_carry_the_same_operation_id()
    {
        using Fixture fixture = new();

        fixture.Boundary.Run(CommandName, () => throw new InvalidOperationException("simulated"));

        string record = fixture.SingleRecordBody();
        string message = Assert.Single(fixture.Presented);
        Assert.Contains(ExtractOperationId(record), message, StringComparison.Ordinal);
    }

    [Fact]
    public void A_command_stage_appears_in_the_record()
    {
        using Fixture fixture = new();

        fixture.Boundary.Run(
            CommandName,
            () =>
            {
                using (fixture.Boundary.EnterStage("export.render"))
                {
                    throw new InvalidOperationException("simulated");
                }
            });

        Assert.Contains("stage=export.render", fixture.SingleRecordBody(), StringComparison.Ordinal);
    }

    [Fact]
    public void A_failure_in_the_second_export_chunk_records_that_chunks_stage()
    {
        using Fixture fixture = new();
        RecordingContinuation continuation = new();
        RecordingProgressView view = new();
        ExportPngOutcome? outcome = null;
        int writes = 0;

        ExportPngCommand.RunChunked(
            ExportRequest(
                RectScene(130),
                onRenderChunk: chunk =>
                {
                    if (chunk == 2)
                    {
                        throw new InvalidOperationException("chunk 2 failed");
                    }
                },
                writeBudgeted: (_, _, _) =>
                {
                    writes++;
                    return OkWrite();
                }),
            continuation,
            result => outcome = result,
            () => view,
            fixture.Boundary);

        continuation.Drain();

        Assert.NotNull(outcome);
        Assert.Equal(ExportPngRefusal.UnexpectedFailure, outcome!.Refusal);
        Assert.Empty(outcome.Message);
        Assert.Equal(0, writes);
        Assert.Equal(1, view.Shows);
        Assert.Equal(1, view.Closes);
        Assert.Single(fixture.Presented);
        Assert.Contains(
            "stage=export.render",
            fixture.SingleRecordBody(),
            StringComparison.Ordinal);
    }

    [Fact]
    public void A_synchronous_render_failure_records_the_render_stage()
    {
        using Fixture fixture = new();

        fixture.Boundary.Run(
            "btnExportPng",
            () => ExportPngCommand.Run(
                ExportRequest(
                    RectScene(1),
                    render: (_, _, _) => throw new InvalidOperationException("render failed")),
                _ => { },
                _ => { },
                fixture.Boundary));

        Assert.Contains(
            "stage=export.render",
            fixture.SingleRecordBody(),
            StringComparison.Ordinal);
    }

    [Fact]
    public void A_copy_preflight_failure_records_the_compose_stage()
    {
        using Fixture fixture = new();
        CopyEditableRequest request = new(
            new ChartScopedTableReader(new ThrowingTableReader(), GanttChartContract.DefaultChart),
            ConfigReader: new StubConfigReader(),
            GridMeasurement: new StubMeasurement(),
            ExportRequestFactory: (_, _, _, _, _) => throw new InvalidOperationException("unreachable"),
            BoundsResolver: (_, _, _) => throw new InvalidOperationException("unreachable"),
            Lifecycle: _ => throw new InvalidOperationException("the lifecycle must not run"),
            StateScope: new Mock<IApplicationStateScope>().Object,
            StagingWriter: new Mock<IShapeWritePort>().Object,
            GroupingPort: new Mock<IShapeGroupingPort>().Object,
            CopyPort: new Mock<IShapeCopyPort>().Object,
            ClipboardReader: new Mock<IClipboardFormatReader>().Object);

        fixture.Boundary.Run(
            "btnCopyEditable",
            () => CopyEditableCommand.Run(request, _ => { }, _ => { }, fixture.Boundary));

        Assert.Contains(
            "stage=copy.compose",
            fixture.SingleRecordBody(),
            StringComparison.Ordinal);
    }

    [Fact]
    public void A_send_preflight_failure_records_the_compose_stage()
    {
        using Fixture fixture = new();
        SendToPowerPointRequest request = new(
            new ChartScopedTableReader(new ThrowingTableReader(), GanttChartContract.DefaultChart),
            ConfigReader: new StubConfigReader(),
            GridMeasurement: new StubMeasurement(),
            ExportRequestFactory: (_, _, _, _, _) => throw new InvalidOperationException("unreachable"),
            BoundsResolver: (_, _, _) => throw new InvalidOperationException("unreachable"),
            Lifecycle: _ => throw new InvalidOperationException("the lifecycle must not run"),
            StateScope: new Mock<IApplicationStateScope>().Object,
            StagingWriter: new Mock<IShapeWritePort>().Object,
            GroupingPort: new Mock<IShapeGroupingPort>().Object,
            CopyPort: new Mock<IShapeCopyPort>().Object,
            ClipboardReader: new Mock<IClipboardFormatReader>().Object,
            PowerPointApplication: new Mock<IPowerPointApplicationPort>().Object,
            PowerPointPaste: new Mock<IPowerPointPastePort>().Object);

        fixture.Boundary.Run(
            "btnSendToPowerPoint",
            () => SendToPowerPointCommand.Run(request, _ => { }, _ => { }, fixture.Boundary));

        Assert.Contains(
            "stage=send.compose",
            fixture.SingleRecordBody(),
            StringComparison.Ordinal);
    }

    [Fact]
    public void A_repair_check_failure_records_the_check_stage()
    {
        using Fixture fixture = new();
        Mock<IConfigIntegrityChecker> checker = new();
        checker
            .Setup(c => c.Check())
            .Throws(new InvalidOperationException("check failed"));

        fixture.Boundary.Run(
            "btnRepairConfig",
            () => RepairConfigCommand.Run(
                checker.Object,
                new Mock<IConfigRepairer>().Object,
                _ => true,
                _ => { },
                boundary: fixture.Boundary));

        Assert.Contains(
            "stage=repair.check",
            fixture.SingleRecordBody(),
            StringComparison.Ordinal);
    }

    [Fact]
    public void A_refresh_read_failure_records_the_read_stage()
    {
        using Fixture fixture = new();
        Mock<IGanttTableReader> table = new();
        table
            .Setup(reader => reader.Read(It.IsAny<GanttChartRef?>()))
            .Throws(new InvalidOperationException("read failed"));
        GanttRefreshOrchestrator orchestrator = new(
            new GanttRefreshDependencies(
                table.Object,
                new Mock<IConfigCatalogueReader>().Object,
                new Mock<IWorksheetProtectionGuard>().Object,
                new Mock<IPanelGridMeasurementPort>().Object,
                new Mock<IDurationWritePort>().Object,
                new Mock<IRowHeightNormalisationPort>().Object,
                new Mock<IOutlineGroupPort>().Object,
                new Mock<ISceneBuildRequestFactory>().Object,
                new Mock<IShapeWritePort>().Object),
            new GanttRefreshOptions(
                StageScope: stage => fixture.Boundary.EnterStage(stage)));

        fixture.Boundary.Run(
            "btnRefreshSheet",
            () => orchestrator.Refresh(ChartContext.Create(GanttChartContract.DefaultChart)));

        Assert.Contains(
            "stage=refresh.read",
            fixture.SingleRecordBody(),
            StringComparison.Ordinal);
    }

    [Fact]
    public void The_innermost_stage_survives_the_using_unwind()
    {
        using Fixture fixture = new();

        fixture.Boundary.Run(
            CommandName,
            () =>
            {
                using (fixture.Boundary.EnterStage("export.preflight"))
                {
                    using (fixture.Boundary.EnterStage("export.render"))
                    {
                        throw new InvalidOperationException("simulated");
                    }
                }
            });

        Assert.Contains("stage=export.render", fixture.SingleRecordBody(), StringComparison.Ordinal);
        Assert.Equal("ribbon-callback", fixture.Boundary.CurrentStage);
    }

    [Fact]
    public void The_office_build_is_recorded_when_the_probe_succeeds()
    {
        using Fixture fixture = new();
        Mock<Microsoft.Office.Interop.Excel.Application> application = new();
        application.SetupGet(a => a.Build).Returns(20430);
        OfficeBuildInfo.Probe(application.Object);
        try
        {
            fixture.Boundary.Run(CommandName, () => throw new InvalidOperationException("simulated"));

            Assert.Contains(
                "excel-build=20430",
                fixture.SingleRecordBody(),
                StringComparison.Ordinal);
        }
        finally
        {
            OfficeBuildInfo.Reset();
        }
    }

    [Fact]
    public void The_office_build_is_unknown_when_the_probe_fails()
    {
        using Fixture fixture = new();

        OfficeBuildInfo.Probe(null);
        Assert.Null(OfficeBuildInfo.Build);

        Mock<Microsoft.Office.Interop.Excel.Application> application = new();
        application
            .SetupGet(a => a.Build)
            .Throws(new COMException("build unavailable", unchecked((int)0x80004005)));
        OfficeBuildInfo.Probe(application.Object);
        Assert.Null(OfficeBuildInfo.Build);

        fixture.Boundary.Run(CommandName, () => throw new InvalidOperationException("simulated"));

        Assert.Contains(
            "excel-build=unknown",
            fixture.SingleRecordBody(),
            StringComparison.Ordinal);
    }

    [Fact]
    public void Rotation_keeps_the_newest_records_and_bounds_the_file_count()
    {
        using Fixture fixture = new(maxFileSizeBytes: 256, maxFileCount: 3);
        OfficeBuildInfo.Reset();

        for (int index = 0; index < 50; index++)
        {
            fixture.Boundary.Run(
                CommandName,
                () => throw new InvalidOperationException("simulated"));
        }

        string[] files = Directory.GetFiles(fixture.Directory, "gantt-creator*.log");
        Assert.InRange(files.Length, 1, 3);
        string active = fixture.Log.LogFilePath!;
        Assert.True(File.Exists(active));
        Assert.Contains(
            $"command={CommandName}",
            ReadShared(active),
            StringComparison.Ordinal);
    }

    [Fact]
    public void A_failed_log_write_still_shows_the_dialog()
    {
        using Fixture fixture = new();
        fixture.Log.Dispose();

        fixture.Boundary.Run(CommandName, () => throw new InvalidOperationException("simulated"));

        Assert.Single(fixture.Presented);
    }

    [Fact]
    public void EnterStage_rejects_blank_names()
    {
        using Fixture fixture = new();

        Assert.ThrowsAny<ArgumentException>(() => fixture.Boundary.EnterStage(null!));
        Assert.Throws<ArgumentException>(() => fixture.Boundary.EnterStage("   "));
    }

    [Fact]
    public void EnterStage_scope_twice_dispose_refuses()
    {
        using Fixture fixture = new();
        IDisposable scope = fixture.Boundary.EnterStage("export.render");

        scope.Dispose();

        Assert.Throws<ObjectDisposedException>(scope.Dispose);
    }

    private static readonly RectD _exportBounds = new(0, 0, 100, 50);

    private static ExportPngRequest ExportRequest(
        GanttScene scene,
        Action<int>? onRenderChunk = null,
        PngWriteBudgeted? writeBudgeted = null,
        PngRender? render = null) =>
        new(
            new EditableExportPreflightRequest(
                new ChartScopedTableReader(new StubTableReader(), GanttChartContract.DefaultChart),
                new StubConfigReader(),
                new StubMeasurement(),
                (_, _, _, _, _) => SceneBuildRequestOutcome.Ok(new SceneBuildRequest()),
                (_, _, _) => new ExportBoundsOutcome(
                    new ExportBounds(_exportBounds),
                    null,
                    null,
                    scene)),
            PngExportTarget.File,
            ChartRenderCurrent: true,
            EnsureCurrent: null,
            new StubDialog("out.png"),
            Clipboard: null,
            InitialDirectory: null,
            PersistFolder: null,
            render ?? ((s, dimensions, background) =>
                SceneRasterRenderer.Render(s, dimensions, background)),
            Encode: static result => PngExportEncoder.Encode(result),
            Write: static (_, _) => OkWrite(),
            TechnicalRecord: null,
            FontResolver: null,
            EncodeBudgeted: static (result, budget) => PngExportEncoder.Encode(result, budget),
            WriteBudgeted: writeBudgeted ?? (static (_, _, _) => OkWrite()),
            OnRenderChunk: onRenderChunk);

    private static PngWriteOutcome OkWrite() => new(true, null, "written", "record");

    private static GanttScene RectScene(int primitiveCount)
    {
        List<ScenePrimitive> primitives = [];
        for (int index = 0; index < primitiveCount; index++)
        {
            primitives.Add(new SceneRect(
                $"rect-{index}",
                SceneOwnerId.Chart,
                ZLayer.ActivityBody,
                new RectD(index % 90, index % 45, 5, 3),
                new SceneStyle("Fixture", fillColour: ColourHex.Parse("#3366CC"))));
        }

        SceneCreationOutcome outcome = GanttScene.TryCreate(
            _exportBounds,
            _exportBounds,
            primitives,
            []);
        Assert.True(outcome.Succeeded);
        return outcome.Scene!;
    }

    /// <summary>
    /// Reads the active log while the rolling writer still holds it open. The
    /// writer uses <see cref="FileShare.ReadWrite"/>, so the reader must allow
    /// the writer's access too; <see cref="File.ReadAllText(string)"/> does not.
    /// </summary>
    private static string ReadShared(string path)
    {
        using FileStream stream = new(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
        using StreamReader reader = new(stream);
        return reader.ReadToEnd();
    }

    [Fact]
    public void AutoOpen_probes_the_office_build_once()
    {
        OfficeBuildInfo.Reset();
        int calls = 0;
        Mock<Microsoft.Office.Interop.Excel.Application> application = new();
        application.SetupGet(a => a.Build).Returns(20430);
        CapturingLog log = new();
        AddInHost host = new(
            () => new AddInIdentity("0.0.0+test", "16.0", "x64", "test.xll", "s7-test"),
            () => log,
            () => new ExcelApplicationAdapter(null),
            () =>
            {
                calls++;
                return application.Object;
            });

        try
        {
            host.AutoOpen();

            Assert.Equal(1, calls);
            Assert.Equal(20430, OfficeBuildInfo.Build);
        }
        finally
        {
            host.AutoClose();
            OfficeBuildInfo.Reset();
        }
    }

    [Fact]
    public void AutoClose_resets_the_office_build()
    {
        OfficeBuildInfo.Reset();
        Mock<Microsoft.Office.Interop.Excel.Application> application = new();
        application.SetupGet(a => a.Build).Returns(20430);
        CapturingLog log = new();
        AddInHost host = new(
            () => new AddInIdentity("0.0.0+test", "16.0", "x64", "test.xll", "s7-test"),
            () => log,
            () => new ExcelApplicationAdapter(null),
            () => application.Object);

        host.AutoOpen();
        Assert.Equal(20430, OfficeBuildInfo.Build);

        host.AutoClose();

        Assert.Null(OfficeBuildInfo.Build);
    }

    private static string ExtractOperationId(string record)
    {
        const string Marker = "op=";
        int start = record.IndexOf(Marker, StringComparison.Ordinal) + Marker.Length;
        int end = record.IndexOf(' ', start);
        return record[start..end];
    }

    private sealed class FixedTimeProvider(DateTimeOffset now) : TimeProvider
    {
        public override DateTimeOffset GetUtcNow() => now;
    }

    private sealed class RecordingContinuation : IExportContinuation
    {
        private readonly Queue<Action> _posted = new();

        public void Post(Action continuation) => _posted.Enqueue(continuation);

        public void Drain()
        {
            while (_posted.Count > 0)
            {
                _posted.Dequeue()();
            }
        }
    }

    private sealed class RecordingProgressView : IExportProgressView
    {
        public int Shows { get; private set; }

        public int Closes { get; private set; }

        public bool CancelRequested => false;

        public void Show() => Shows++;

        public void Refresh()
        {
        }

        public void SetStage(string message)
        {
        }

        public void Close() => Closes++;
    }

    private sealed class StubDialog(string? path) : ISaveFileDialogPort
    {
        public string? PickPath(string suggestedFileName, string? initialDirectory) => path;
    }

    private sealed class StubTableReader : IGanttTableReader
    {
        public GanttTableReadOutcome Read(GanttChartRef? chart) => GanttTableReadOutcome.Ok([]);

        public GanttTableReadOutcome Read(GanttChartRef? chart, IReadOnlyList<int> rowNumbers) =>
            GanttTableReadOutcome.Ok([]);
    }

    /// <summary>The table read every compose/read stage test makes fail.</summary>
    private sealed class ThrowingTableReader : IGanttTableReader
    {
        public GanttTableReadOutcome Read(GanttChartRef? chart) =>
            throw new InvalidOperationException("table read failed");

        public GanttTableReadOutcome Read(GanttChartRef? chart, IReadOnlyList<int> rowNumbers) =>
            throw new InvalidOperationException("table read failed");
    }

    private sealed class StubConfigReader : IConfigCatalogueReader
    {
        public ConfigSchemaObservation? ObserveSchema() => null;

        public ConfigReadOutcome Read() => ConfigReadOutcome.Ok(
            "wb-id",
            new Dictionary<string, string>(),
            GanttStyleRegistry.Empty,
            new Dictionary<string, double>());
    }

    private sealed class StubMeasurement : IPanelGridMeasurementPort
    {
        public PanelGridOutcome Measure(
            IReadOnlyList<string> includedColumns,
            IReadOnlyList<double>? rowHeights = null,
            GanttChartRef? chart = null) =>
            PanelGridOutcome.Ok(
                PanelCellGrid.TryCreate(
                    [new PanelColumn("Type", 60.0)],
                    [15.0],
                    15.0,
                    null).Grid!);
    }

    private sealed class Fixture : IDisposable
    {
        internal Fixture(long maxFileSizeBytes = 1_048_576, int maxFileCount = 3)
        {
            Directory = Path.Combine(
                Path.GetTempPath(),
                "gantt-r92-" + Guid.NewGuid().ToString("N"));
            _ = System.IO.Directory.CreateDirectory(Directory);
            Log = new RollingLog(
                Directory,
                "gantt-creator",
                maxFileSizeBytes,
                maxFileCount,
                redactor: null,
                new FixedTimeProvider(_fixedNow));
            OfficeBuildInfo.Reset();
            Boundary = new CommandBoundary(new FixedTimeProvider(_fixedNow), Presented.Add);
            Boundary.SetLog(Log);
        }

        internal string Directory { get; }

        internal RollingLog Log { get; }

        internal CommandBoundary Boundary { get; }

        internal List<string> Presented { get; } = [];

        internal string RecordText()
        {
            string path = Log.LogFilePath
                ?? throw new InvalidOperationException("The log has no active file.");
            return ReadShared(path);
        }

        internal string SingleRecordBody()
        {
            string text = RecordText();
            string line = text
                .Split('\n')
                .Select(candidate => candidate.TrimEnd('\r'))
                .Single(candidate => candidate.Contains("CommandError: ", StringComparison.Ordinal));
            int start = line.IndexOf("CommandError: ", StringComparison.Ordinal);
            return line[start..];
        }

        public void Dispose()
        {
            Log.Dispose();
            try
            {
                System.IO.Directory.Delete(Directory, recursive: true);
            }
            catch (IOException)
            {
                // A leftover temp directory is not a test failure.
            }
            catch (UnauthorizedAccessException)
            {
                // A leftover temp directory is not a test failure.
            }
        }
    }
}

/// <summary>The non-parallel collection for the session-scoped Office build.</summary>
// CA1515: xUnit requires collection definitions to be public.
#pragma warning disable CA1515
[CollectionDefinition("OfficeBuildInfo", DisableParallelization = true)]
public class OfficeBuildInfoCollectionDefinition
{
}
#pragma warning restore CA1515
