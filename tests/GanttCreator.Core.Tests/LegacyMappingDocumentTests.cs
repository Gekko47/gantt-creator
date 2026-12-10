using System.Globalization;
using System.Text;

namespace GanttCreator.Core.Tests;

/// <summary>
/// Pins the R9.6 manual migration document at its fixed home: the 18-row
/// mapping block, the derived <c>Duration</c> rule, the catalogue Type names,
/// the synthetic fixture and the documented limitations.
/// </summary>
public class LegacyMappingDocumentTests
{
    private const string MappingHeader = "target,rule,legacy_source";
    private const string ExpectedRowsHeader =
        "| Type | Activity ID | Description | Start | Finish | Duration |";

    private static string Document => File.ReadAllText(LocateDocument());

    [Fact]
    public void The_document_exists_at_the_fixed_home()
    {
        string path = LocateDocument();

        Assert.True(
            File.Exists(path),
            $"R9.6 requires the migration document at the fixed home '{path}'.");
        Assert.EndsWith(
            Path.Combine("docs", "LEGACY-MIGRATION.md"),
            path,
            StringComparison.Ordinal);
        Assert.False(string.IsNullOrWhiteSpace(Document));
    }

    [Fact]
    public void The_mapping_block_lists_all_eighteen_targets_in_schema_order()
    {
        IReadOnlyList<GanttTableColumn> schema = GanttTableSchema.Default.Columns;
        Assert.Equal(18, schema.Count);

        IReadOnlyList<MappingRow> rows = ParseMappingBlock(Document);

        Assert.Equal(18, rows.Count);
        Assert.Equal(schema.Select(column => column.Name), rows.Select(row => row.Target));
    }

    [Fact]
    public void Every_target_name_is_a_schema_column()
    {
        IReadOnlyList<MappingRow> rows = ParseMappingBlock(Document);
        foreach (MappingRow row in rows)
        {
            Assert.True(
                GanttTableSchema.Default.TryGetColumn(row.Target, out _),
                $"The mapping target '{row.Target}' is not a GanttTableSchema.Default column.");
        }

        // Positive control: a planted target that the schema does not own fails
        // the parser and names itself, so a future typo cannot pass silently.
        List<MappingRow> planted = rows
            .Select(row => row.Target == "Finish"
                ? new MappingRow("Not A Column", row.Rule, row.Source)
                : row)
            .ToList();

        InvalidOperationException error = Assert.Throws<InvalidOperationException>(
            () => ParseMappingBlock(BuildCsvBlock(planted)));
        Assert.Contains("Not A Column", error.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void Duration_is_documented_as_derived_and_read_only_visible()
    {
        MappingRow duration = Assert.Single(
            ParseMappingBlock(Document),
            row => row.Target == "Duration");
        Assert.Equal("derived", duration.Rule);
        Assert.Equal(string.Empty, duration.Source);

        Assert.True(GanttTableSchema.Default.TryGetColumn("Duration", out GanttTableColumn? column));
        Assert.NotNull(column);
        Assert.True(column.IsRequired);
        Assert.Equal(GanttColumnAccess.ReadOnlyVisible, column.Access);
        Assert.True(column.IsLocked);
        Assert.False(column.IsHidden);

        string tableRow = MappingTableRow(Document, 6);
        Assert.Contains("`Duration`", tableRow, StringComparison.Ordinal);
        Assert.Contains("derived", tableRow, StringComparison.OrdinalIgnoreCase);
        Assert.Contains("read-only visible", tableRow, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public void Every_required_authoring_column_is_mapped_or_documented_as_generated()
    {
        Dictionary<string, MappingRow> rows = ParseMappingBlock(Document)
            .ToDictionary(row => row.Target, StringComparer.Ordinal);

        List<GanttTableColumn> authoring = GanttTableSchema.Default.Columns
            .Where(column => column.IsRequired && column.Access == GanttColumnAccess.Authoring)
            .ToList();
        Assert.Equal(5, authoring.Count);

        foreach (GanttTableColumn column in authoring)
        {
            MappingRow row = rows[column.Name];
            Assert.Equal("mapped", row.Rule);
            Assert.False(
                string.IsNullOrWhiteSpace(row.Source),
                $"The required authoring column '{column.Name}' has no representative legacy source.");
        }

        foreach (GanttTableColumn column in GanttTableSchema.Default.Columns
            .Where(column => column.IsRequired && column.Access != GanttColumnAccess.Authoring))
        {
            Assert.NotEqual("mapped", rows[column.Name].Rule);
        }
    }

    [Fact]
    public void The_type_values_in_the_example_are_catalogue_display_names()
    {
        IReadOnlyList<ExpectedRow> expected = ParseExpectedRows(Document);

        Assert.Equal(3, expected.Count);
        foreach (ExpectedRow row in expected)
        {
            Assert.True(
                EntityTypeCatalog.TryParse(row.Type, out GanttEntityType type),
                $"The documented expected row names the unknown Type '{row.Type}'.");
            Assert.Equal(row.Type, EntityTypeCatalog.Format(type));
        }

        Assert.Contains(expected, row => row.Type == "As-Planned Activity");
        Assert.Contains(expected, row => row.Type == "As-Planned Milestone");
    }

    [Fact]
    public void An_unknown_type_display_name_fails()
    {
        Assert.False(EntityTypeCatalog.TryParse("Not A Type", out _));

        // A legacy label is a source value, not a workbook Type. These three are
        // the names a migration is most likely to copy by mistake.
        Assert.False(EntityTypeCatalog.TryParse("Task", out _));
        Assert.False(EntityTypeCatalog.TryParse("Milestone", out _));
        Assert.False(EntityTypeCatalog.TryParse("Activity", out _));

        // Format must refuse an identity the catalogue does not own.
        Assert.Throws<ArgumentOutOfRangeException>(
            () => EntityTypeCatalog.Format((GanttEntityType)999));
    }

    [Fact]
    public void The_synthetic_example_maps_to_the_documented_expected_rows()
    {
        (string[] header, List<string[]> records) = ReadFixture();

        string[] expectedHeader =
        [
            "Activity",
            "LegacyType",
            "Start",
            "Finish",
            "WBS",
            "Notes",
            "Resource",
            "PercentComplete",
            "Predecessors",
        ];
        Assert.Equal(expectedHeader, header);
        Assert.Equal(3, records.Count);

        List<GanttRowDto> mapped = records
            .Select((record, index) => MapRow(record, index))
            .ToList();

        string[] expectedDescriptions = ["Mobilise", "Excavate", "Foundations complete"];
        Assert.Equal(expectedDescriptions, mapped.Select(row => row.Description));

        IReadOnlyList<ExpectedRow> documented = ParseExpectedRows(Document);
        Assert.Equal(mapped.Count, documented.Count);

        for (int index = 0; index < mapped.Count; index++)
        {
            GanttRowDto row = mapped[index];
            ExpectedRow expected = documented[index];

            Assert.Equal(row.TypeText, expected.Type);
            Assert.Equal(row.ActivityId, expected.ActivityId);
            Assert.Equal(row.Description, expected.Description);
            Assert.Equal(
                row.Start?.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture) ?? "(blank)",
                expected.Start);
            Assert.Equal(
                row.Finish?.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture) ?? "(blank)",
                expected.Finish);
            Assert.Equal("(engine)", expected.Duration);
        }

        GanttRowDto milestone = mapped[2];
        Assert.Equal(EntityTypeCatalog.Format(GanttEntityType.AsPlannedMilestone), milestone.TypeText);
        Assert.Null(milestone.Finish);

        foreach (GanttRowDto row in mapped)
        {
            Assert.Null(row.Id);
            Assert.Null(row.LaneId);
            Assert.Null(row.StackIndex);
            Assert.Null(row.Duration);
            Assert.Null(row.ParentId);
            Assert.Null(row.SiblingOrder);
            Assert.Null(row.StyleKey);
            Assert.Null(row.LabelPositionText);
            Assert.Null(row.DateLabelPositionText);
            Assert.Null(row.FillColourText);
            Assert.Null(row.StrokeColourText);
            Assert.Null(row.Visible);
            Assert.Null(row.SortOrder);
        }
    }

    [Fact]
    public void The_fixture_contains_no_customer_identifiers()
    {
        string fixture = File.ReadAllText(LocateFixture());
        (_, List<string[]> records) = ReadFixture();

        Assert.Equal(3, records.Count);
        foreach (string[] record in records)
        {
            Assert.StartsWith("CD-", record[6], StringComparison.Ordinal);
        }

        Assert.Contains("CD-", fixture, StringComparison.Ordinal);
        Assert.Contains("Synthetic", Document, StringComparison.Ordinal);

        Assert.DoesNotContain("@", fixture, StringComparison.Ordinal);
        Assert.DoesNotContain("http://", fixture, StringComparison.OrdinalIgnoreCase);
        Assert.DoesNotContain("https://", fixture, StringComparison.OrdinalIgnoreCase);
        Assert.DoesNotContain("mailto:", fixture, StringComparison.OrdinalIgnoreCase);
        Assert.DoesNotContain("www.", fixture, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public void A_cpm_or_dependency_column_is_documented_as_unmappable()
    {
        string limitations = Section(Document, "## Limitations");

        Assert.Contains("Predecessors", limitations, StringComparison.Ordinal);
        Assert.Contains("PercentComplete", limitations, StringComparison.Ordinal);

        // Documented as unmappable rather than mapped: the names are absent from
        // the schema and from every mapping row's legacy source.
        Assert.False(GanttTableSchema.Default.TryGetColumn("Predecessors", out _));
        Assert.False(GanttTableSchema.Default.TryGetColumn("PercentComplete", out _));

        foreach (MappingRow row in ParseMappingBlock(Document))
        {
            Assert.DoesNotContain("Predecessors", row.Source, StringComparison.OrdinalIgnoreCase);
            Assert.DoesNotContain("PercentComplete", row.Source, StringComparison.OrdinalIgnoreCase);
        }
    }

    [Fact]
    public void A_missing_duration_row_fails_the_parser()
    {
        List<MappingRow> rows = ParseMappingBlock(Document)
            .Where(row => row.Target != "Duration")
            .ToList();

        InvalidOperationException error = Assert.Throws<InvalidOperationException>(
            () => ParseMappingBlock(BuildCsvBlock(rows)));

        Assert.Contains("Duration", error.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void A_duplicate_target_fails_the_parser()
    {
        List<MappingRow> rows = ParseMappingBlock(Document).ToList();
        rows.Add(rows.First(row => row.Target == "Start"));

        InvalidOperationException error = Assert.Throws<InvalidOperationException>(
            () => ParseMappingBlock(BuildCsvBlock(rows)));

        Assert.Contains("Start", error.Message, StringComparison.Ordinal);
        Assert.Contains("duplicate", error.Message, StringComparison.OrdinalIgnoreCase);
    }

    /// <summary>
    /// Walks up from the test binary to the repository root, mirroring
    /// <c>CoreBoundaryTests.LocateCoreSourceRoot</c>, so the test reads the
    /// committed document rather than an output copy.
    /// </summary>
    private static string LocateRepositoryRoot()
    {
        var directory = new DirectoryInfo(AppContext.BaseDirectory);
        while (directory is not null)
        {
            string candidate = Path.Combine(directory.FullName, "src", "GanttCreator.Core");
            if (Directory.Exists(candidate))
            {
                return directory.FullName;
            }

            directory = directory.Parent;
        }

        throw new DirectoryNotFoundException(
            "Could not locate src/GanttCreator.Core from the test binary.");
    }

    private static string LocateDocument() =>
        Path.Combine(LocateRepositoryRoot(), "docs", "LEGACY-MIGRATION.md");

    private static string LocateFixture() =>
        Path.Combine(LocateRepositoryRoot(), "tests", "fixtures", "legacy", "legacy-sample.csv");

    private static (string[] Header, List<string[]> Records) ReadFixture()
    {
        string path = LocateFixture();
        Assert.True(File.Exists(path), $"The synthetic legacy fixture is missing at '{path}'.");

        string[] lines = File.ReadAllLines(path);
        Assert.NotEmpty(lines);

        return (
            lines[0].Split(','),
            lines
                .Skip(1)
                .Where(line => !string.IsNullOrWhiteSpace(line))
                .Select(line => line.Split(','))
                .ToList());
    }

    private static GanttRowDto MapRow(string[] record, int index)
    {
        Assert.Equal(9, record.Length);

        string activity = record[0];
        string legacyType = record[1];
        DateOnly start = DateOnly.ParseExact(record[2], "yyyy-MM-dd", CultureInfo.InvariantCulture);

        string typeName = legacyType switch
        {
            "Task" => EntityTypeCatalog.Format(GanttEntityType.AsPlannedActivity),
            "Milestone" => EntityTypeCatalog.Format(GanttEntityType.AsPlannedMilestone),
            _ => throw new InvalidOperationException(
                $"The fixture names the unmapped legacy type '{legacyType}'."),
        };

        DateOnly? finish = legacyType == "Milestone"
            ? null
            : DateOnly.ParseExact(record[3], "yyyy-MM-dd", CultureInfo.InvariantCulture);

        return new GanttRowDto(
            rowNumber: index + 1,
            id: null,
            laneId: null,
            stackIndex: null,
            typeText: typeName,
            description: activity,
            start: start,
            finish: finish,
            parentId: null,
            styleKey: null,
            labelPositionText: null,
            fillColourText: null,
            strokeColourText: null,
            visible: null,
            sortOrder: null,
            dateLabelPositionText: null,
            activityId: record[4]);
    }

    private static List<MappingRow> ParseMappingBlock(string document)
    {
        string[] lines = ExtractCsvBlock(document)
            .Split('\n', StringSplitOptions.RemoveEmptyEntries);

        Assert.True(
            lines.Length >= 2,
            "The machine-readable mapping block must hold a header and 18 rows.");
        Assert.Equal(MappingHeader, lines[0].Trim());

        List<MappingRow> rows = [];
        HashSet<string> seen = new(StringComparer.Ordinal);

        foreach (string line in lines.Skip(1))
        {
            string[] fields = line.Split(',');
            Assert.Equal(3, fields.Length);

            string target = fields[0].Trim();
            string rule = fields[1].Trim();
            string source = fields[2].Trim();

            if (!GanttTableSchema.Default.TryGetColumn(target, out _))
            {
                throw new InvalidOperationException(
                    $"The mapping block names the unknown target '{target}'.");
            }

            if (!seen.Add(target))
            {
                throw new InvalidOperationException(
                    $"The mapping block duplicates the target '{target}'.");
            }

            rows.Add(new MappingRow(target, rule, source));
        }

        foreach (GanttTableColumn column in GanttTableSchema.Default.Columns)
        {
            if (!seen.Contains(column.Name))
            {
                throw new InvalidOperationException(
                    $"The mapping block is missing the target '{column.Name}'.");
            }
        }

        return rows;
    }

    private static string ExtractCsvBlock(string document)
    {
        List<string> block = [];
        bool inside = false;
        int blocks = 0;

        foreach (string raw in document.Split('\n'))
        {
            string line = raw.TrimEnd('\r');

            if (!inside)
            {
                if (string.Equals(line.Trim(), "```csv", StringComparison.Ordinal))
                {
                    blocks++;
                    inside = true;
                }

                continue;
            }

            if (string.Equals(line.Trim(), "```", StringComparison.Ordinal))
            {
                inside = false;
                continue;
            }

            block.Add(line);
        }

        if (blocks != 1 || inside)
        {
            throw new InvalidOperationException(
                $"The document must contain exactly one closed fenced csv block; found {blocks} open block(s).");
        }

        return string.Join('\n', block);
    }

    private static string BuildCsvBlock(IEnumerable<MappingRow> rows)
    {
        StringBuilder builder = new();
        _ = builder.AppendLine("```csv");
        _ = builder.AppendLine(MappingHeader);

        foreach (MappingRow row in rows)
        {
            _ = builder.AppendLine(
                CultureInfo.InvariantCulture,
                $"{row.Target},{row.Rule},{row.Source}");
        }

        _ = builder.AppendLine("```");
        return builder.ToString();
    }

    private static List<ExpectedRow> ParseExpectedRows(string document)
    {
        string[] lines = document.Split('\n');
        int header = Array.FindIndex(
            lines,
            line => string.Equals(line.TrimEnd('\r').Trim(), ExpectedRowsHeader, StringComparison.Ordinal));
        Assert.True(
            header >= 0,
            $"The document must contain the expected-rows table header '{ExpectedRowsHeader}'.");

        List<ExpectedRow> rows = [];
        for (int index = header + 1; index < lines.Length; index++)
        {
            string line = lines[index].TrimEnd('\r').Trim();
            if (!line.StartsWith('|'))
            {
                break;
            }

            if (IsSeparatorRow(line))
            {
                continue;
            }

            string[] cells = line
                .Split('|', StringSplitOptions.TrimEntries)
                .Skip(1)
                .SkipLast(1)
                .ToArray();

            Assert.Equal(6, cells.Length);
            rows.Add(new ExpectedRow(cells[0], cells[1], cells[2], cells[3], cells[4], cells[5]));
        }

        return rows;
    }

    private static bool IsSeparatorRow(string line)
    {
        string[] cells = line.Split('|');
        for (int index = 1; index < cells.Length - 1; index++)
        {
            if (cells[index].Trim().Trim('-', ':').Length > 0)
            {
                return false;
            }
        }

        return true;
    }

    private static string MappingTableRow(string document, int number)
    {
        string prefix = $"| {number} |";
        string? line = document
            .Split('\n')
            .Select(candidate => candidate.TrimEnd('\r'))
            .FirstOrDefault(candidate => candidate.StartsWith(prefix, StringComparison.Ordinal));

        Assert.NotNull(line);
        return line;
    }

    private static string Section(string document, string heading)
    {
        string[] lines = document.Split('\n');
        int start = Array.FindIndex(
            lines,
            line => string.Equals(line.TrimEnd('\r').Trim(), heading, StringComparison.Ordinal));
        Assert.True(start >= 0, $"The document has no section '{heading}'.");

        StringBuilder builder = new();
        for (int index = start + 1; index < lines.Length; index++)
        {
            string line = lines[index].TrimEnd('\r');
            if (line.StartsWith("## ", StringComparison.Ordinal))
            {
                break;
            }

            _ = builder.AppendLine(line);
        }

        return builder.ToString();
    }

    private sealed record MappingRow(string Target, string Rule, string Source);

    private sealed record ExpectedRow(
        string Type,
        string ActivityId,
        string Description,
        string Start,
        string Finish,
        string Duration);
}
