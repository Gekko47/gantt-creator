using System.Runtime.InteropServices;
using GanttCreator.Core.Logging;
using GanttCreator.Office;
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
