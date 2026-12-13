using System.Globalization;

namespace GanttCreator.Architecture.Tests;

/// <summary>
/// Schema validation for the supported Office matrix (R10.1): the committed
/// Markdown table at <c>docs/SUPPORTED-OFFICE-MATRIX.md</c> is the contract,
/// and this class is its validator. No production code is involved; the test
/// parses the document. The five facts pin the live table; the five positive
/// controls prove each check fires on a constructed bad row.
/// </summary>
public sealed class SupportedOfficeMatrixTests
{
    private static readonly string[] ExpectedColumns =
    [
        "Host ID", "Role", "Windows build", "Office edition/SKU", "Office build",
        "Channel", "Bitness", "Result", "Evidence", "Date",
    ];

    private static readonly string[] ClosedResults = ["supported", "unsupported", "untested"];

    private const int HostIdColumn = 0;
    private const int ResultColumn = 7;
    private const int EvidenceColumn = 8;
    private const int DateColumn = 9;

    [Fact]
    public void Every_matrix_row_has_the_ten_columns_in_order()
    {
        (string[] header, List<string[]> rows) = LoadMatrix();
        Assert.Equal(ExpectedColumns, header);
        Assert.All(rows, row => Assert.Equal(ExpectedColumns.Length, row.Length));
    }

    [Fact]
    public void Every_result_is_in_the_closed_set()
    {
        (_, List<string[]> rows) = LoadMatrix();
        Assert.All(rows, row => Assert.Contains(
            StripBackticks(row[ResultColumn]), ClosedResults));
    }

    [Fact]
    public void A_supported_row_cites_an_existing_evidence_path_and_a_date()
    {
        string root = FindRepositoryRoot();
        (_, List<string[]> rows) = LoadMatrix();
        foreach (string[] row in rows.Where(r => ResultOf(r) == "supported"))
        {
            string? evidencePath = ExtractEvidencePath(row[EvidenceColumn]);
            Assert.False(string.IsNullOrWhiteSpace(evidencePath),
                $"Supported row '{HostOf(row)}' cites no evidence path.");
            string resolved = Path.Combine(root,
                evidencePath.Replace('/', Path.DirectorySeparatorChar));
            Assert.True(File.Exists(resolved),
                $"Supported row '{HostOf(row)}' evidence path does not resolve: {evidencePath}");
            Assert.True(DateTime.TryParseExact(row[DateColumn].Trim(), "yyyy-MM-dd",
                    CultureInfo.InvariantCulture, DateTimeStyles.None, out _),
                $"Supported row '{HostOf(row)}' date is not yyyy-MM-dd: {row[DateColumn]}");
        }
    }

    [Fact]
    public void An_unsupported_row_states_its_reason()
    {
        (_, List<string[]> rows) = LoadMatrix();
        Assert.All(
            rows.Where(r => ResultOf(r) == "unsupported"),
            row => Assert.False(string.IsNullOrWhiteSpace(row[EvidenceColumn]),
                $"Unsupported row '{HostOf(row)}' states no reason."));
    }

    [Fact]
    public void The_clean_windows_11_row_is_supported()
    {
        (_, List<string[]> rows) = LoadMatrix();
        List<string[]> clean = [.. rows.Where(r => HostOf(r) == "clean-win11")];
        string[] row = Assert.Single(clean);
        Assert.Equal("supported", ResultOf(row));
    }

    [Fact]
    public void Consumers_name_the_matrix_path_and_the_supported_selection_rule()
    {
        string root = FindRepositoryRoot();
        foreach (string workItem in new[]
                 {
                     "docs/work-items/R9.7-crash-recovery-matrix.md",
                     "docs/work-items/R10.5-full-suite-run.md",
                 })
        {
            string text = File.ReadAllText(Path.Combine(root,
                workItem.Replace('/', Path.DirectorySeparatorChar)));
            Assert.Contains("SUPPORTED-OFFICE-MATRIX.md", text, StringComparison.Ordinal);
            Assert.Contains("supported", text, StringComparison.Ordinal);
        }
    }

    [Fact]
    public void A_row_with_a_missing_column_fails_the_column_check()
    {
        string[] row = ValidRow("runner-primary", "`supported`", "`docs/STATUS.md`", "2026-11-24");
        List<string> errors = Validate(ExpectedColumns, [row[..9]], FindRepositoryRoot());
        Assert.Contains(errors, e => e.Contains("10 columns", StringComparison.Ordinal));
    }

    [Fact]
    public void An_unknown_result_fails_the_closed_set_check()
    {
        string[] row = ValidRow("runner-primary", "`pending`", "`docs/STATUS.md`", "2026-11-24");
        List<string> errors = Validate(ExpectedColumns, [row], FindRepositoryRoot());
        Assert.Contains(errors, e => e.Contains("closed set", StringComparison.Ordinal));
    }

    [Fact]
    public void A_supported_row_with_no_evidence_fails_the_evidence_check()
    {
        string[] row = ValidRow("runner-primary", "`supported`", "", "2026-11-24");
        List<string> errors = Validate(ExpectedColumns, [row], FindRepositoryRoot());
        Assert.Contains(errors, e => e.Contains("cites no evidence path", StringComparison.Ordinal));
    }

    [Fact]
    public void A_supported_row_with_a_malformed_date_fails_the_date_check()
    {
        string[] row = ValidRow("runner-primary", "`supported`", "`docs/STATUS.md`", "24/11/2026");
        List<string> errors = Validate(ExpectedColumns, [row], FindRepositoryRoot());
        Assert.Contains(errors, e => e.Contains("not yyyy-MM-dd", StringComparison.Ordinal));
    }

    [Fact]
    public void An_unsupported_row_with_an_empty_reason_fails_the_reason_check()
    {
        string[] row = ValidRow("x86-office", "`unsupported`", "", "—");
        List<string> errors = Validate(ExpectedColumns, [row], FindRepositoryRoot());
        Assert.Contains(errors, e => e.Contains("states no reason", StringComparison.Ordinal));
    }

    private static (string[] Header, List<string[]> Rows) LoadMatrix()
    {
        string path = Path.Combine(FindRepositoryRoot(), "docs", "SUPPORTED-OFFICE-MATRIX.md");
        Assert.True(File.Exists(path), $"The supported Office matrix is missing: {path}");
        return ParseMatrix(File.ReadAllText(path));
    }

    private static (string[] Header, List<string[]> Rows) ParseMatrix(string markdown)
    {
        var table = new List<string[]>();
        foreach (string rawLine in markdown.Split('\n'))
        {
            string line = rawLine.Trim();
            if (!line.StartsWith('|'))
            {
                continue;
            }

            string[] cells = line.Trim('|').Split('|').Select(c => c.Trim()).ToArray();
            if (cells.All(c => c.Length > 0 && c.All(ch => ch is '-' or ':')))
            {
                continue;
            }

            table.Add(cells);
        }

        Assert.NotEmpty(table);
        return (table[0], table.Skip(1).ToList());
    }

    private static List<string> Validate(string[] header, List<string[]> rows, string repositoryRoot)
    {
        var errors = new List<string>();
        if (!header.SequenceEqual(ExpectedColumns))
        {
            errors.Add($"header must be the ten columns in order: {string.Join(", ", ExpectedColumns)}");
        }

        foreach (string[] row in rows)
        {
            string host = row.Length > 0 ? StripBackticks(row[HostIdColumn]) : "?";
            if (row.Length != ExpectedColumns.Length)
            {
                errors.Add($"{host}: expected 10 columns, found {row.Length}");
                continue;
            }

            string result = ResultOf(row);
            if (!ClosedResults.Contains(result))
            {
                errors.Add($"{host}: result '{result}' is outside the closed set supported|unsupported|untested");
                continue;
            }

            if (result == "supported")
            {
                string? evidencePath = ExtractEvidencePath(row[EvidenceColumn]);
                if (string.IsNullOrWhiteSpace(evidencePath))
                {
                    errors.Add($"{host}: supported row cites no evidence path");
                }
                else if (!File.Exists(Path.Combine(repositoryRoot,
                             evidencePath.Replace('/', Path.DirectorySeparatorChar))))
                {
                    errors.Add($"{host}: supported row evidence path does not resolve: {evidencePath}");
                }

                if (!DateTime.TryParseExact(row[DateColumn].Trim(), "yyyy-MM-dd",
                        CultureInfo.InvariantCulture, DateTimeStyles.None, out _))
                {
                    errors.Add($"{host}: supported row date is not yyyy-MM-dd: {row[DateColumn]}");
                }
            }
            else if (result == "unsupported" && string.IsNullOrWhiteSpace(row[EvidenceColumn]))
            {
                errors.Add($"{host}: unsupported row states no reason");
            }
        }

        return errors;
    }

    private static string[] ValidRow(string hostId, string result, string evidence, string date) =>
    [
        $"`{hostId}`", "self-hosted runner", "Windows 11 25H2 26200",
        "Microsoft 365 desktop (O365HomePremRetail)", "16.0.20625.20142",
        "Current Channel", "x64", result, evidence, date,
    ];

    private static string ResultOf(string[] row) =>
        row.Length > ResultColumn ? StripBackticks(row[ResultColumn]) : "";

    private static string HostOf(string[] row) =>
        row.Length > HostIdColumn ? StripBackticks(row[HostIdColumn]) : "";

    private static string StripBackticks(string cell) => cell.Trim().Trim('`');

    private static string? ExtractEvidencePath(string evidenceCell)
    {
        string[] backtickParts = evidenceCell.Split('`');
        if (backtickParts.Length >= 3)
        {
            return backtickParts[1].Trim();
        }

        string[] tokens = evidenceCell.Split(' ', StringSplitOptions.RemoveEmptyEntries);
        return tokens.Length > 0 ? tokens[0].Trim('`') : null;
    }

    private static string FindRepositoryRoot()
    {
        DirectoryInfo? directory = new(AppContext.BaseDirectory);
        while (directory is not null)
        {
            if (File.Exists(Path.Combine(directory.FullName, "docs", "SUPPORTED-OFFICE-MATRIX.md")))
            {
                return directory.FullName;
            }

            directory = directory.Parent;
        }

        throw new DirectoryNotFoundException(
            "The repository root (the ancestor containing docs/SUPPORTED-OFFICE-MATRIX.md) was not found from "
            + AppContext.BaseDirectory + ".");
    }
}
