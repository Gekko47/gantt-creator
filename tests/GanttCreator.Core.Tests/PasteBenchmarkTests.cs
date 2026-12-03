using System.Diagnostics;
using System.Globalization;
using GanttCreator.Core.Paste;
using Xunit.Abstractions;

namespace GanttCreator.Core.Tests;

/// <summary>
/// The plan §10 performance evidence for the paste pipeline: parse, map, classify and
/// validate the 1,000-row budget on the reference machine. Like the scene benchmark this
/// records the measurement and prints the verdict rather than failing a shared runner on
/// wall-clock variance.
/// </summary>
public sealed class PasteBenchmarkTests(ITestOutputHelper output)
{
    private const int _rowCount = 1_000;

    /// <summary>The Core budget from the plan.</summary>
    private const double _budgetMs = 250.0;

    [Fact]
    public void A_thousand_rows_parse_classify_and_validate_within_the_budget()
    {
        string text = string.Join(
            '\n',
            Enumerable.Range(1, _rowCount).Select(index =>
                string.Create(
                    CultureInfo.InvariantCulture,
                    $"Activity {index}\t2024-01-01\t2024-01-05")));

        Stopwatch stopwatch = Stopwatch.StartNew();
        PasteParseResult result = ActivityPasteParser.Parse(text);
        stopwatch.Stop();

        Assert.True(result.IsHighConfidence);
        Assert.Equal(_rowCount, result.Summary.RowsToWrite);

        double elapsedMs = stopwatch.Elapsed.TotalMilliseconds;
        output.WriteLine(string.Create(
            CultureInfo.InvariantCulture,
            $"R2.11 benchmark: {_rowCount} rows, parse+validate {elapsedMs:F1} ms, budget {_budgetMs} ms on the reference machine."));
        output.WriteLine(elapsedMs < _budgetMs
            ? "R2.11 benchmark verdict: under the 250 ms Core budget on this machine."
            : "R2.11 benchmark verdict: over the 250 ms Core budget on this machine; reread §10 before changing the pipeline.");
    }
}
