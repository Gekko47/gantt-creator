using System.Text.RegularExpressions;

namespace GanttCreator.Architecture.Tests;

/// <summary>
/// Pins the live defect GC-20261203-085920-309-01: the Excel-DNA interop types
/// <c>Worksheet.Rows</c> as dynamic, so a member call chained onto a <c>Rows[...]</c>
/// indexer binds through the C# runtime binder. The binder looks for the PIA accessor
/// name on the COM object (for example <c>get_Resize</c>), which the COM object does not
/// expose, and the command throws <c>RuntimeBinderException</c>.
/// </summary>
/// <remarks>
/// The fix is always the same: hold the indexed row in a statically typed
/// <c>Excel.Range</c> local, then call the PIA member on that local. This test fails if
/// any Office source reintroduces the chained shape. It has a positive control so the
/// rule cannot pass vacuously.
/// </remarks>
public sealed partial class DynamicComIndexerTests
{
    /// <summary>A member access chained directly onto a <c>Rows[...]</c> indexer.</summary>
    [GeneratedRegex(@"\.Rows\s*\[[^\]]*\]\s*\.", RegexOptions.CultureInvariant)]
    private static partial Regex ChainedRowsIndexer();

    [Fact]
    public void No_office_source_chains_a_member_call_onto_a_Rows_indexer()
    {
        List<string> violations = ChainedIndexerViolations(ReadOfficeSources());

        Assert.True(
            violations.Count == 0,
            "Chained Rows[...] member calls bind dynamically and fail on the COM object: "
            + string.Join(" | ", violations));
    }

    [Fact]
    public void The_chained_indexer_checker_flags_the_known_failure_shape()
    {
        const string source =
            "Excel.Range target = worksheet.Rows[3].get_Resize(count, Type.Missing);";

        List<string> violations = ChainedIndexerViolations(
            new Dictionary<string, string>(StringComparer.Ordinal) { ["Sample.cs"] = source });

        _ = Assert.Single(violations);
        Assert.Equal("Sample.cs:1", violations[0]);
    }

    [Fact]
    public void The_chained_indexer_checker_accepts_a_typed_local()
    {
        const string source = """
            Excel.Range allRows = worksheet.Rows;
            Excel.Range rowRange = allRows[3];
            Excel.Range target = rowRange.get_Resize(count, Type.Missing);
            """;

        Assert.Empty(ChainedIndexerViolations(
            new Dictionary<string, string>(StringComparer.Ordinal) { ["Sample.cs"] = source }));
    }

    private static List<string> ChainedIndexerViolations(
        IReadOnlyDictionary<string, string> sources)
    {
        List<string> violations = [];
        foreach (KeyValuePair<string, string> pair in
            sources.OrderBy(pair => pair.Key, StringComparer.Ordinal))
        {
            string code = StripComments(pair.Value);
            foreach (Match match in ChainedRowsIndexer().Matches(code))
            {
                int line = 1 + code.AsSpan(0, match.Index).Count('\n');
                violations.Add($"{pair.Key}:{line}");
            }
        }

        return violations;
    }

    private static string StripComments(string source)
    {
        string withoutBlocks = BlockComments().Replace(source, string.Empty);
        return LineComments().Replace(withoutBlocks, string.Empty);
    }

    [GeneratedRegex(@"/\*.*?\*/", RegexOptions.Singleline)]
    private static partial Regex BlockComments();

    [GeneratedRegex(@"//[^\r\n]*")]
    private static partial Regex LineComments();

    private static Dictionary<string, string> ReadOfficeSources()
    {
        string directory = Path.Combine(LocateRepoRoot(), "src", "GanttCreator.Office");
        return Directory.GetFiles(directory, "*.cs")
            .ToDictionary(
                file => Path.GetFileName(file),
                File.ReadAllText,
                StringComparer.Ordinal);
    }

    private static string LocateRepoRoot()
    {
        DirectoryInfo? dir = new(
            Path.GetDirectoryName(typeof(DynamicComIndexerTests).Assembly.Location)!);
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
}
