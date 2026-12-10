using System.IO;
using System.Net.Http;
using System.Reflection;
using System.Runtime.InteropServices;

namespace GanttCreator.Architecture.Tests;

/// <summary>
/// R9.8 standing network guard. Every shipped assembly is scanned for a
/// forbidden assembly reference, a call-family IL member, or a forbidden
/// P/Invoke module; a warning or a skipped type fails the guard just as a
/// finding does. The positive controls are test-only fixtures compiled into
/// this assembly, which <see cref="ShippedAssemblyLocator"/> never returns.
/// </summary>
public sealed class NetworkApiGuardTests
{
    private static readonly string[] ZeroSkipAssemblyFileNames =
    [
        "GanttCreator.Office.dll",
        "GanttCreator.AddIn.dll",
    ];

    private static readonly string[] ExpectedShippedAssemblyFileNames =
    [
        "GanttCreator.Core.dll",
        "GanttCreator.Office.dll",
        "GanttCreator.Raster.dll",
        "GanttCreator.AddIn.dll",
    ];

    private static readonly string[] PlantedScannerWarning =
    [
        "GanttCreator.TestType could not be resolved.",
    ];

    public static TheoryData<string> ShippedAssemblyPaths()
    {
        var paths = new TheoryData<string>();
        foreach (var path in ShippedAssemblyLocator.LocateAll())
        {
            paths.Add(path);
        }

        return paths;
    }

    [Theory]
    [MemberData(nameof(ShippedAssemblyPaths))]
    public void Every_shipped_assembly_has_no_forbidden_reference_member_or_pinvoke(string assemblyPath)
    {
        var result = NetworkApiScanner.Scan(assemblyPath);

        Assert.True(
            result.Findings.Count == 0 && result.Warnings.Count == 0 && result.TypesSkipped == 0,
            $"Assembly '{assemblyPath}' is not clean. " +
            $"Findings: {DescribeFindings(result)}. " +
            $"Warnings: {string.Join(" | ", result.Warnings)}. " +
            $"Types read: {result.TypesRead}; skipped: {result.TypesSkipped}.");

        result.AssertClean();
        Assert.Empty(result.Findings);
        Assert.Empty(result.Warnings);
        Assert.Equal(0, result.TypesSkipped);
        Assert.True(result.TypesRead > 0, $"No types were read from '{assemblyPath}'.");
    }

    [Fact]
    public void The_shipped_assembly_set_is_complete()
    {
        var paths = ShippedAssemblyLocator.LocateAll();

        Assert.Equal(4, paths.Count);
        Assert.Equal(
            ExpectedShippedAssemblyFileNames,
            paths.Select(path => Path.GetFileName(path) ?? string.Empty).ToArray());
        Assert.All(paths, path => Assert.True(File.Exists(path), $"Missing shipped assembly '{path}'."));
    }

    [Fact]
    public void The_addin_and_office_assemblies_load_with_zero_skipped_types()
    {
        // The explicit proof for the test-project target-framework decision:
        // the two -windows assemblies must enumerate every type under the
        // Windows Desktop runtime the Excel host uses. A null entry would be a
        // skipped type and fail this fact, not produce a false clean pass.
        foreach (var fileName in ZeroSkipAssemblyFileNames)
        {
            var assemblyPath = ShippedAssemblyLocator.Locate(fileName);
            var result = NetworkApiScanner.Scan(assemblyPath);

            result.AssertClean();
            Assert.True(result.TypesRead > 0, $"No types were read from '{assemblyPath}'.");
            Assert.Equal(0, result.TypesSkipped);
            Assert.Empty(result.Warnings);
        }
    }

    [Fact]
    public void A_scanner_warning_fails_the_guard()
    {
        // A skipped assembly can never produce a green guard: a warning alone
        // fails, and a skipped-type count alone fails.
        var warned = new NetworkApiScanResult(
            Array.Empty<NetworkApiFinding>(),
            PlantedScannerWarning,
            1,
            0);
        var warningException = Assert.Throws<InvalidOperationException>(warned.AssertClean);
        Assert.Contains(
            "GanttCreator.TestType could not be resolved.",
            warningException.Message,
            StringComparison.Ordinal);

        var skipped = new NetworkApiScanResult(
            Array.Empty<NetworkApiFinding>(),
            Array.Empty<string>(),
            1,
            1);
        var skippedException = Assert.Throws<InvalidOperationException>(skipped.AssertClean);
        Assert.Contains("skipped type", skippedException.Message, StringComparison.Ordinal);

        // Non-vacuity: the clean shape does not throw.
        new NetworkApiScanResult(Array.Empty<NetworkApiFinding>(), Array.Empty<string>(), 1, 0).AssertClean();
    }

    [Fact]
    public void The_scanner_rejects_a_test_fixture_that_references_HttpClient()
    {
        // Positive control: this test assembly carries HttpClientFixture only.
        // The finding proves the IL rule resolves a constructor token; the
        // reference rule alone would only name the System.Net.Http assembly.
        var result = NetworkApiScanner.Scan(typeof(NetworkApiGuardTests).Assembly.Location);

        Assert.Contains(
            result.Findings,
            finding => finding.Kind == "il"
                && finding.Member.Contains("System.Net.Http.HttpClient", StringComparison.Ordinal));
    }

    [Fact]
    public void The_scanner_rejects_a_test_fixture_that_imports_wininet()
    {
        var result = NetworkApiScanner.Scan(typeof(NetworkApiGuardTests).Assembly.Location);

        Assert.Contains(
            result.Findings,
            finding => finding.Kind == "pinvoke"
                && finding.Member.Contains("wininet.dll", StringComparison.Ordinal));
    }

    [Fact]
    public void The_scanner_ignores_a_non_network_pinvoke()
    {
        var result = NetworkApiScanner.Scan(typeof(NetworkApiGuardTests).Assembly.Location);
        var pinvokeFindings = result.Findings.Where(finding => finding.Kind == "pinvoke").ToArray();

        Assert.DoesNotContain(
            pinvokeFindings,
            finding => finding.Member.Contains("user32.dll", StringComparison.Ordinal));

        // Non-vacuity: the same scan does see the forbidden P/Invoke fixture.
        Assert.Contains(
            pinvokeFindings,
            finding => finding.Member.Contains("wininet.dll", StringComparison.Ordinal));
    }

    [Fact]
    public void The_scanner_rejects_a_planted_System_Net_Sockets_reference()
    {
        var planted = NetworkApiScanner.ScanReferences([new AssemblyName("System.Net.Sockets")]);
        var finding = Assert.Single(planted);
        Assert.Equal("reference", finding.Kind);
        Assert.Equal("System.Net.Sockets", finding.Member);

        // The documented exclusions are not forbidden references: their
        // network types are caught by the type-prefix rule instead.
        var excluded = NetworkApiScanner.ScanReferences(
        [
            new AssemblyName("System.Net.Primitives"),
            new AssemblyName("System.IO.Pipes"),
        ]);
        Assert.Empty(excluded);
    }

    [Fact]
    public void Scan_rejects_a_missing_assembly_path()
    {
        var missingFile = Path.Combine(
            Path.GetTempPath(),
            $"gantt-creator-missing-{Guid.NewGuid():N}.dll");
        var missingFileException = Assert.Throws<FileNotFoundException>(
            () => NetworkApiScanner.Scan(missingFile));
        Assert.Contains(missingFile, missingFileException.Message, StringComparison.Ordinal);

        var missingDirectory = Path.Combine(
            Path.GetTempPath(),
            $"gantt-creator-missing-dir-{Guid.NewGuid():N}");
        Directory.CreateDirectory(missingDirectory);
        try
        {
            Assert.Throws<DirectoryNotFoundException>(
                () => NetworkApiScanner.Scan(missingDirectory));
        }
        finally
        {
            Directory.Delete(missingDirectory);
        }
    }

    private static string DescribeFindings(NetworkApiScanResult result) =>
        result.Findings.Count == 0
            ? "none"
            : string.Join("; ", result.Findings.Select(f => $"[{f.Kind}] {f.Member}"));

    /// <summary>
    /// Test-only positive-control fixture: construction of an HttpClient is a
    /// forbidden IL member call. Never part of a shipped assembly.
    /// </summary>
    private static class HttpClientFixture
    {
        internal static string DescribeClientType()
        {
            using var client = new HttpClient();
            return client.GetType().FullName ?? string.Empty;
        }
    }

    /// <summary>
    /// Test-only positive-control fixture: a forbidden native module import.
    /// Never part of a shipped assembly.
    /// </summary>
    private static class WininetFixture
    {
        [DllImport("wininet.dll")]
        [DefaultDllImportSearchPaths(DllImportSearchPath.System32)]
        private static extern bool InternetGetConnectedState(out int flags, int reserved);
    }

    /// <summary>
    /// Test-only negative-control fixture: a non-network native module import
    /// that must not be a finding. Never part of a shipped assembly.
    /// </summary>
    private static class User32Fixture
    {
        [DllImport("user32.dll")]
        [DefaultDllImportSearchPaths(DllImportSearchPath.System32)]
        private static extern uint GetDoubleClickTime();
    }
}
