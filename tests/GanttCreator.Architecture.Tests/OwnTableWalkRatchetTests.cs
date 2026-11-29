namespace GanttCreator.Architecture.Tests;

/// <summary>
/// R11.3b: pins the set of Office files that still resolve a chart table themselves.
/// </summary>
/// <remarks>
/// <para>
/// ADR-0078 D4 makes <c>IGanttChartLocator</c> the one answer to "which table is the Gantt table". The
/// conversion is deliberately incremental, so this test is a ratchet: every file in the pinned list
/// performs its own walk today, a file may leave the list only by being converted, and a new file that
/// starts a walk fails the build until it is converted or added here on purpose. Without it the
/// conversion could stall silently and a new adapter could quietly reintroduce first-match resolution.
/// </para>
/// <para>
/// This is not the same guard as <c>ChartLookupSingleAuthorityTests</c>: that one forbids a re-inlined
/// <c>string.Equals</c> comparison, while this one counts the files that call the shared predicate to
/// walk the workbook.
/// </para>
/// </remarks>
public sealed class OwnTableWalkRatchetTests
{
    /// <summary>
    /// The Office files that must pass a resolved chart to the shared walk, in place of their own
    /// first-match resolution. Conversion deletes the entry.
    /// </summary>
    private static readonly string[] _filesToConvert =
    [
        "src/GanttCreator.Office/ExcelColumnPresentationRestorer.cs",
        "src/GanttCreator.Office/ExcelColumnVisibilityPort.cs",
        "src/GanttCreator.Office/ExcelConfigIntegrityChecker.cs",
        "src/GanttCreator.Office/ExcelGanttRowIdentityRepairer.cs",
        "src/GanttCreator.Office/ExcelGanttRowInserter.cs",
        "src/GanttCreator.Office/ExcelGanttTableReader.cs",
        "src/GanttCreator.Office/ExcelGanttValidationReporter.cs",
        "src/GanttCreator.Office/ExcelInsertedRowSelector.cs",
        "src/GanttCreator.Office/ExcelLabelPositionMutator.cs",
        "src/GanttCreator.Office/ExcelPanelGridMeasurement.cs",
        "src/GanttCreator.Office/ExcelRowWarningHighlighter.cs",
        "src/GanttCreator.Office/ExcelSelectionIdentifier.cs",
        "src/GanttCreator.Office/ExcelShapeWriter.Host.cs",
        "src/GanttCreator.Office/ExcelSheetChangeAnalyzer.cs",
        "src/GanttCreator.Office/ExcelStyleKeyMutator.cs",
        "src/GanttCreator.Office/ExcelTypeChangeNormaliser.cs",
        "src/GanttCreator.Office/ExcelWorkbookInitialiser.cs",
        "src/GanttCreator.Office/ExcelWorkbookRecovery.cs",
        "src/GanttCreator.Office/ExcelWorksheetProtectionPort.cs",
        "src/GanttCreator.Office/StagingShapeAdapter.cs",
    ];

    /// <summary>
    /// The file that calls the contract predicate directly and forever: the locator, which decides which
    /// table is a chart's. It is a destination, not a target, so it never leaves the set. The shared walker
    /// does not call the predicate itself — it applies the one it is handed — and the fact below pins that.
    /// </summary>
    private static readonly string[] _permanentAuthorityFiles =
    [
        "src/GanttCreator.Office/ExcelGanttChartLocator.cs",
    ];

    [Fact]
    public void The_own_walk_set_is_exactly_the_pinned_list()
    {
        string root = FindRepositoryRoot();
        string officeRoot = Path.Combine(root, "src", "GanttCreator.Office");

        List<string> actual = [];
        foreach (string file in Directory.EnumerateFiles(officeRoot, "*.cs", SearchOption.TopDirectoryOnly))
        {
            string relative = Path.GetRelativePath(root, file).Replace('\\', '/');
            if (CallsTheSharedPredicate(File.ReadAllText(file)))
            {
                actual.Add(relative);
            }
        }

        actual.Sort(StringComparer.Ordinal);
        string[] expected = [.. _filesToConvert.Concat(_permanentAuthorityFiles).Order(StringComparer.Ordinal)];

        Assert.Equal(expected, actual);
    }

    [Fact]
    public void The_walker_still_applies_the_predicate_it_is_handed()
    {
        string walker = File.ReadAllText(Path.Combine(
            FindRepositoryRoot(), "src", "GanttCreator.Office", "GanttChartTableWalk.cs"));

        Assert.Contains("isContractTable(", walker, StringComparison.Ordinal);
    }

    [Fact]
    public void The_detector_fires_on_the_shared_predicate()
    {
        Assert.True(CallsTheSharedPredicate("if (GanttChartContract.IsDataTableName(located.Name))"));
        Assert.True(CallsTheSharedPredicate("if (Core.GanttChartContract.IsDataTableName(listObject.Name))"));
        Assert.True(CallsTheSharedPredicate("if (GanttChartContract.IsDataTableNameExact(table.Name))"));
    }

    [Fact]
    public void The_detector_ignores_a_method_group_passed_to_the_shared_walker() =>
        Assert.False(CallsTheSharedPredicate(
            "GanttChartTableWalk.TryLocate(sheets, chart, this, GanttChartContract.IsDataTableName, out _, out _);"));

    [Fact]
    public void The_detector_ignores_a_file_without_the_call() =>
        Assert.False(CallsTheSharedPredicate("string name = table.Name;"));

    /// <summary>
    /// Whether a source text calls the shared predicate: both the owning type and the member name with an
    /// open parenthesis must appear. A method-group argument (<c>GanttChartContract.IsDataTableName</c>
    /// passed to the shared walker) has no parenthesis and is therefore not a call site.
    /// </summary>
    /// <param name="text">One source file's text.</param>
    /// <returns><see langword="true"/> when the file calls the predicate.</returns>
    private static bool CallsTheSharedPredicate(string text) =>
        text.Contains("GanttChartContract", StringComparison.Ordinal)
        && (text.Contains("IsDataTableName(", StringComparison.Ordinal)
            || text.Contains("IsDataTableNameExact(", StringComparison.Ordinal));

    private static string FindRepositoryRoot()
    {
        DirectoryInfo? directory = new(AppContext.BaseDirectory);
        while (directory is not null)
        {
            if (Directory.Exists(Path.Combine(directory.FullName, "src", "GanttCreator.Office")))
            {
                return directory.FullName;
            }

            directory = directory.Parent;
        }

        throw new InvalidOperationException("Could not locate the repository root from the test output directory.");
    }
}
