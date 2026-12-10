using System.IO;
using System.Reflection;

namespace GanttCreator.Architecture.Tests;

// artifact-source: verify-quick.ps1 -> 'build Release -warnaserror'
// The shipped GanttCreator assemblies consumed here are produced by the
// 'build Release -warnaserror' step of scripts/verify-quick.ps1 and
// scripts/verify.ps1 (docs/02-ARCHITECTURE.md build-pipeline artifact
// contract). Debug output is also accepted so a plain `dotnet test` is not
// artificially red.
/// <summary>
/// R9.8 static offline audit. Locates the compiled shipped assemblies by
/// path, matching the <c>CoreBoundaryTests.LocateCoreAssembly</c> pattern so
/// the architecture suite keeps no <c>ProjectReference</c> to production.
/// A missing build is a named <see cref="DirectoryNotFoundException"/>, so a
/// silently absent assembly can never produce a clean scan.
/// </summary>
internal static class ShippedAssemblyLocator
{
    /// <summary>
    /// The complete shipped assembly set, in the order
    /// <see cref="LocateAll"/> returns them. A new production project must be
    /// added here deliberately; <c>The_shipped_assembly_set_is_complete</c>
    /// pins the count.
    /// </summary>
    private static readonly string[] ShippedAssemblyFileNames =
    [
        "GanttCreator.Core.dll",
        "GanttCreator.Office.dll",
        "GanttCreator.Raster.dll",
        "GanttCreator.AddIn.dll",
    ];

    /// <summary>
    /// Locates every shipped assembly under the test's active build
    /// configuration and returns exactly the four paths, in the declared
    /// order.
    /// </summary>
    internal static IReadOnlyList<string> LocateAll()
    {
        var located = new string[ShippedAssemblyFileNames.Length];
        for (int i = 0; i < ShippedAssemblyFileNames.Length; i++)
        {
            located[i] = Locate(ShippedAssemblyFileNames[i]);
        }

        return located;
    }

    /// <summary>
    /// Locates one shipped assembly by file name: enumerates
    /// <c>src/<Project>/bin/<Configuration>/</c> recursively,
    /// excludes the <c>ref/</c> and <c>publish/</c> directories, orders the
    /// candidates ordinally, and returns the first match.
    /// </summary>
    /// <exception cref="DirectoryNotFoundException">
    /// The assembly is not present under the active configuration, which means
    /// the build is missing.
    /// </exception>
    internal static string Locate(string assemblyFileName)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(assemblyFileName);

        var configuration = ActiveTestConfiguration();
        var projectName = Path.GetFileNameWithoutExtension(assemblyFileName);
        var binRoot = Path.Combine(FindRepositoryRoot(), "src", projectName, "bin", configuration);
        if (!Directory.Exists(binRoot))
        {
            throw new DirectoryNotFoundException(
                $"Could not locate {assemblyFileName} under src/{projectName}/bin/{configuration}/ " +
                $"(the active test configuration). Build the '{configuration}' configuration " +
                "before running these tests.");
        }

        var match = Directory
            .EnumerateFiles(binRoot, assemblyFileName, SearchOption.AllDirectories)
            .Where(path => !HasExcludedSegment(binRoot, path))
            .OrderBy(path => path, StringComparer.Ordinal)
            .FirstOrDefault();

        return match ?? throw new DirectoryNotFoundException(
            $"Could not locate {assemblyFileName} under src/{projectName}/bin/{configuration}/. " +
            $"Build the '{configuration}' configuration before running these tests.");
    }

    private static bool HasExcludedSegment(string binRoot, string path)
    {
        var relative = Path.GetRelativePath(binRoot, path);
        return relative
            .Split(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar)
            .Any(segment => segment.Equals("ref", StringComparison.Ordinal)
                || segment.Equals("publish", StringComparison.Ordinal));
    }

    private static string ActiveTestConfiguration()
    {
        // The test binary lives under tests/<Project>/bin/<Configuration>/<TFM>/,
        // so the TFM folder names its parent as the active build configuration
        // (the CoreBoundaryTests.ActiveTestConfiguration rule). A Debug
        // `dotnet test` therefore inspects the Debug output rather than a stale
        // Release artifact.
        var dir = new DirectoryInfo(Path.GetDirectoryName(Assembly.GetExecutingAssembly().Location)!);
        while (dir is not null)
        {
            if (dir.Name.StartsWith("net10.0", StringComparison.Ordinal))
            {
                return dir.Parent?.Name ?? "Release";
            }

            dir = dir.Parent;
        }

        throw new DirectoryNotFoundException(
            "Could not determine the active build configuration from the test output path: " +
            Assembly.GetExecutingAssembly().Location);
    }

    private static string FindRepositoryRoot()
    {
        var dir = new DirectoryInfo(Path.GetDirectoryName(Assembly.GetExecutingAssembly().Location)!);
        while (dir is not null)
        {
            if (File.Exists(Path.Combine(dir.FullName, "GanttCreator.slnx"))
                && Directory.Exists(Path.Combine(dir.FullName, "src"))
                && Directory.Exists(Path.Combine(dir.FullName, "tests")))
            {
                return dir.FullName;
            }

            dir = dir.Parent;
        }

        throw new DirectoryNotFoundException("Could not locate the repository root from the test binary.");
    }
}
