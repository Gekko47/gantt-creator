using System.Text;
using Microsoft.CodeAnalysis;
using Microsoft.CodeAnalysis.CSharp;
using Microsoft.CodeAnalysis.CSharp.Syntax;

namespace GanttCreator.Architecture.Tests;
public sealed partial class ProtectionGuardFirstTests
{
    [Fact]
    public void Checker_accepts_the_guard_port_shape()
    {
        const string GuardPortShape = """
            class Adapter
            {
                private readonly IWorksheetProtectionGuard _guard;

                void Write()
                {
                    if (_guard.Query() != ProtectionGuardOutcome.NotProtected)
                    {
                        return;
                    }

                    sheet.Range["A1"].Value2 = values;
                }
            }
            """;

        var violations = ProtectionOrderViolations(
            Sources(("src/GanttCreator.Office/Adapter.cs", GuardPortShape)),
            [new MutatingAdapter("src/GanttCreator.Office/Adapter.cs", "Write")]);

        Assert.Empty(violations);
    }

    [Fact]
    public void Checker_ignores_comments_and_message_strings()
    {
        // The only protection-looking text is a comment and a string literal;
        // neither may satisfy the rule (and a '==' comparison is not a write).
        const string CommentOnly = """
            class Adapter
            {
                void Write()
                {
                    // ProtectContents is not checked here.
                    sheet.Range["A1"].Value2 = "set ProtectContents first";
                    if (sheet.ProtectContents == true)
                    {
                        return;
                    }
                }
            }
            """;

        var violations = ProtectionOrderViolations(
            Sources(("src/GanttCreator.Office/Adapter.cs", CommentOnly)),
            [new MutatingAdapter("src/GanttCreator.Office/Adapter.cs", "Write")]);

        Assert.NotEmpty(violations);
    }

    [Fact]
    public void Checker_does_not_flag_a_read_only_adapter_file()
    {
        const string MutatingAdapterShape = """
            class Adapter
            {
                void Write()
                {
                    if (IsWorksheetProtected(sheet))
                    {
                        return;
                    }

                    sheet.Range["A1"].Value2 = values;
                }
            }
            """;
        const string ReadOnlyAdapter = """
            class Reader
            {
                object? Read()
                {
                    return sheet.ProtectContents;
                }
            }
            """;

        var registered = new[] { "src/GanttCreator.Office/Adapter.cs" };

        Assert.Empty(DiscoveryViolations(
            Sources(
                ("src/GanttCreator.Office/Adapter.cs", MutatingAdapterShape),
                ("src/GanttCreator.Office/Reader.cs", ReadOnlyAdapter)),
            registered));
        Assert.Empty(ClassificationViolations(
            Sources(
                ("src/GanttCreator.Office/Adapter.cs", MutatingAdapterShape),
                ("src/GanttCreator.Office/Reader.cs", ReadOnlyAdapter)),
            registered,
            ["src/GanttCreator.Office/Reader.cs"]));
    }

    [Fact]
    public void Checker_flags_an_unregistered_mutating_file()
    {
        const string Unregistered = """
            class Inserter
            {
                void Add()
                {
                    table.ListRows.Add();
                }
            }
            """;

        var violations = DiscoveryViolations(
            Sources(
                ("src/GanttCreator.Office/Adapter.cs", "class Adapter { }"),
                ("src/GanttCreator.Office/Inserter.cs", Unregistered)),
            ["src/GanttCreator.Office/Adapter.cs"]);

        Assert.NotEmpty(violations);
    }

    [Fact]
    public void Checker_treats_shape_creation_as_a_data_mutation()
    {
        // Positive control for the four R4.1 shape-creation patterns: a file whose
        // only mutation is AddShape must be discovered as mutating, so the live
        // shape writer cannot be auto-classified read-only and escape the guard
        // ordering.
        const string ShapeWriterShape = """
            class Writer
            {
                void Create()
                {
                    if (IsWorksheetProtected(sheet))
                    {
                        return;
                    }

                    shapes.AddShape(0, 0f, 0f, 10f, 10f);
                }
            }
            """;

        var registered = new[] { "src/GanttCreator.Office/Writer.cs" };

        Assert.Empty(DiscoveryViolations(
            Sources(("src/GanttCreator.Office/Writer.cs", ShapeWriterShape)),
            registered));
        Assert.Empty(ProtectionOrderViolations(
            Sources(("src/GanttCreator.Office/Writer.cs", ShapeWriterShape)),
            [new MutatingAdapter("src/GanttCreator.Office/Writer.cs", "Create")]));
    }

    [Fact]
    public void Checker_flags_a_shape_writer_that_mutates_before_the_guard()
    {
        // The negative of the control above: same patterns, wrong order.
        const string MutationFirst = """
            class Writer
            {
                void Create()
                {
                    shapes.AddShape(0, 0f, 0f, 10f, 10f);
                    if (IsWorksheetProtected(sheet))
                    {
                        return;
                    }
                }
            }
            """;

        Assert.NotEmpty(ProtectionOrderViolations(
            Sources(("src/GanttCreator.Office/Writer.cs", MutationFirst)),
            [new MutatingAdapter("src/GanttCreator.Office/Writer.cs", "Create")]));
    }

    [Fact]
    public void Checker_flags_a_stale_registration()
    {
        // A registered file that no longer mutates anything is drift too: the
        // registry must not claim protection work for a read-only file.
        var violations = DiscoveryViolations(
            Sources(("src/GanttCreator.Office/Adapter.cs", "class Adapter { }")),
            ["src/GanttCreator.Office/Adapter.cs"]);

        Assert.NotEmpty(violations);
    }

    [Fact]
    public void Checker_ignores_an_equality_comparison_of_a_geometry_member()
    {
        // The negative control for the two R4.7D members. `.RowHeight=` and
        // `.OutlineLevel=` were plain substrings, and `==` CONTAINS them -- so a file
        // that only ever compared a row height was discovered as a mutating adapter and
        // made to carry guard-first ordering it had no reason to have. A comparison
        // mutates nothing, so it must classify as read-only.
        const string ComparisonOnly = """
            class Reader
            {
                bool Matches(Range row, double expected)
                {
                    return row.RowHeight == expected;
                }

                bool MatchesLevel(Range row, object level)
                {
                    return row.OutlineLevel == level;
                }
            }
            """;

        var sources = Sources(("src/GanttCreator.Office/Reader.cs", ComparisonOnly));

        Assert.Empty(DiscoveryViolations(sources, []));
        Assert.Empty(ProtectionOrderViolations(sources, []));
    }

    [Fact]
    public void Checker_treats_an_assignment_of_a_geometry_member_as_a_mutation()
    {
        // The positive control for the two rows above: the same members, assigned.
        // Without this, deleting `AssignedMutationMembers` from
        // `ContainsMutationShape` would leave the comparison test green while the two
        // geometry writers were auto-classified read-only and escaped the guard
        // ordering silently -- which is exactly what the original missing patterns
        // would have caused.
        const string AssignsRowHeight = """
            class Adapter
            {
                void Apply()
                {
                    if (IsWorksheetProtected(sheet))
                    {
                        return;
                    }

                    row.RowHeight = 18;
                }
            }
            """;
        const string AssignsOutlineLevel = """
            class Adapter
            {
                void Apply()
                {
                    if (IsWorksheetProtected(sheet))
                    {
                        return;
                    }

                    range.OutlineLevel = 1;
                }
            }
            """;

        foreach (string source in new[] { AssignsRowHeight, AssignsOutlineLevel })
        {
            var sources = Sources(("src/GanttCreator.Office/Adapter.cs", source));
            var registered = new[] { "src/GanttCreator.Office/Adapter.cs" };

            Assert.Empty(
                DiscoveryViolations(sources, registered));
            Assert.Empty(
                ProtectionOrderViolations(sources, [new MutatingAdapter("src/GanttCreator.Office/Adapter.cs", "Apply")]));
        }
    }

    [Fact]
    public void Checker_flags_a_geometry_mutation_that_precedes_the_protection_read()
    {
        // The ordering control for the same two members: an assignment after the guard
        // is fine, the same assignment before it is a violation. This is what proves
        // `FirstMutationIndex` locates the ASSIGNMENT -- if it located the first
        // `.RowHeight=` substring instead, this file's guard read would still be
        // reported as coming first.
        const string MutationFirst = """
            class Adapter
            {
                void Apply()
                {
                    row.RowHeight = 18;
                    if (IsWorksheetProtected(sheet))
                    {
                        return;
                    }
                }
            }
            """;

        Assert.NotEmpty(ProtectionOrderViolations(
            Sources(("src/GanttCreator.Office/Adapter.cs", MutationFirst)),
            [new MutatingAdapter("src/GanttCreator.Office/Adapter.cs", "Apply")]));
    }

    [Fact]
    public void Checker_does_not_report_a_comparison_as_the_mutation_the_order_is_measured_against()
    {
        // The first mutation here is the COMPARISON on line 8; the real assignment is
        // several lines later. If `FirstMutationIndex` matched the comparison, the
        // protection read on line 11 would appear to come AFTER it and this file would
        // be wrongly reported as mutating before its guard.
        const string CompareThenReadThenAssign = """
            class Adapter
            {
                void Apply()
                {
                    if (row.RowHeight == expected)
                    {
                        return;
                    }

                    if (IsWorksheetProtected(sheet))
                    {
                        return;
                    }

                    row.RowHeight = 18;
                }
            }
            """;

        Assert.Empty(ProtectionOrderViolations(
            Sources(("src/GanttCreator.Office/Adapter.cs", CompareThenReadThenAssign)),
            [new MutatingAdapter("src/GanttCreator.Office/Adapter.cs", "Apply")]));
    }

    [Fact]
    public void Checker_reports_an_unclassified_file()
    {
        var violations = ClassificationViolations(
            Sources(
                ("src/GanttCreator.Office/Adapter.cs", "class Adapter { }"),
                ("src/GanttCreator.Office/Newcomer.cs", "class Newcomer { }")),
            ["src/GanttCreator.Office/Adapter.cs"],
            []);

        Assert.NotEmpty(violations);
    }

    // ---- Checker ----

    /// <summary>
    /// Returns one message per mutating-adapter source that is neither
    /// registered nor represented in the declared read-only set.
    /// </summary>
    /// <param name="sources">Repo-relative path → source text.</param>
    /// <param name="registeredPaths">The registered mutating adapters.</param>
    /// <param name="readOnlyPaths">The declared read-only Office sources.</param>
    /// <returns>One message per unclassified file; empty when every file is classified.</returns>
    private static List<string> ClassificationViolations(
        Dictionary<string, string> sources,
        string[] registeredPaths,
        string[] readOnlyPaths)
    {
        var classified = new HashSet<string>(registeredPaths, StringComparer.Ordinal);
        foreach (var path in readOnlyPaths)
        {
            _ = classified.Add(path);
        }

        return sources.Keys
            .Where(path => !classified.Contains(path))
            .Order(StringComparer.Ordinal)
            .Select(path => $"{path} is not classified as a mutating adapter or as read-only.")
            .ToList();
    }

    /// <summary>
    /// Returns one message per discovery mismatch: a file that mutates without
    /// being registered, or a registered file that no longer mutates.
    /// </summary>
    /// <param name="sources">Repo-relative path → source text.</param>
    /// <param name="registeredPaths">The registered mutating adapters.</param>
    /// <returns>One message per mismatch; empty when discovery and registry agree.</returns>
    private static List<string> DiscoveryViolations(
        Dictionary<string, string> sources,
        string[] registeredPaths)
    {
        var discovered = sources
            .Where(pair => ContainsMutationShape(CodeOnly(pair.Value)))
            .Select(pair => pair.Key)
            .Order(StringComparer.Ordinal)
            .ToArray();
        var registered = registeredPaths.Order(StringComparer.Ordinal).ToArray();

        var violations = new List<string>();
        violations.AddRange(discovered
            .Except(registered, StringComparer.Ordinal)
            .Select(path => $"{path} mutates workbook content but is not registered as a mutating adapter."));
        violations.AddRange(registered
            .Except(discovered, StringComparer.Ordinal)
            .Select(path => $"{path} is registered as a mutating adapter but no mutation shape was found in it."));
        return violations;
    }

    /// <summary>
    /// Returns one message per registered adapter whose entry point does not
    /// consult protection, or whose file consults protection only after its
    /// first data mutation.
    /// </summary>
    /// <param name="sources">Repo-relative path → source text.</param>
    /// <param name="adapters">The registered mutating adapters.</param>
    /// <returns>One message per violation; empty when the order rule holds.</returns>
    private static List<string> ProtectionOrderViolations(
        Dictionary<string, string> sources,
        IEnumerable<MutatingAdapter> adapters)
    {
        var violations = new List<string>();

        foreach (var adapter in adapters)
        {
            if (!sources.TryGetValue(adapter.RelativePath, out var source))
            {
                violations.Add($"{adapter.RelativePath} was not found among the Office sources.");
                continue;
            }

            var code = CodeOnly(source);

            if (!ContainsMutationShape(code))
            {
                violations.Add(
                    $"{adapter.RelativePath} is registered as a mutating adapter but no mutation shape was found in it.");
                continue;
            }

            var protectionIndex = FirstPatternIndex(code, ProtectionReadPatterns);
            if (protectionIndex < 0)
            {
                violations.Add(
                    $"{adapter.RelativePath} never consults protection " +
                    "(" + string.Join(", ", ProtectionReadPatterns) + ").");
                continue;
            }

            if (protectionIndex > FirstMutationIndex(code))
            {
                violations.Add(
                    $"{adapter.RelativePath} mutates workbook content before its first protection read.");
            }

            if (!EntryMethodConsultsProtection(source, adapter.EntryMethod))
            {
                violations.Add(
                    $"{adapter.EntryMethod} in {adapter.RelativePath} does not consult protection before it runs.");
            }
        }

        return violations;
    }

    /// <summary>
    /// Returns whether the named method's own tokens include a protection
    /// read, so an adapter cannot keep the check in an unreachable helper.
    /// </summary>
    /// <param name="source">The adapter source text.</param>
    /// <param name="methodName">The entry-point method name.</param>
    /// <returns><see langword="true"/> when the method consults protection.</returns>
    private static bool EntryMethodConsultsProtection(string source, string methodName)
    {
        var method = CSharpSyntaxTree.ParseText(source)
            .GetRoot()
            .DescendantNodes()
            .OfType<MethodDeclarationSyntax>()
            .FirstOrDefault(candidate => string.Equals(
                candidate.Identifier.ValueText,
                methodName,
                StringComparison.Ordinal));

        return method is not null
            && FirstPatternIndex(TokenText(method), ProtectionReadPatterns) >= 0;
    }

    /// <summary>
    /// Returns whether the code contains a data-mutation shape.
    /// </summary>
    /// <param name="code">Token text with comments and string contents removed.</param>
    /// <returns><see langword="true"/> when a mutation shape is present.</returns>
    private static bool ContainsMutationShape(string code) =>
        ContainsAnyAssignment(code)
        || DataMutationPatterns.Any(pattern => code.Contains(pattern, StringComparison.Ordinal));

    /// <summary>
    /// Returns whether any of the assignment-only members is assigned.
    /// </summary>
    /// <param name="code">Token text with comments and string contents removed.</param>
    /// <returns><see langword="true"/> when one is assigned rather than compared.</returns>
    private static bool ContainsAnyAssignment(string code) =>
        AssignedMutationMembers.Any(member => ContainsAssignment(code, member));

    /// <summary>
    /// Returns whether the token text assigns to <paramref name="member"/> (a
    /// following <c>=</c> means the occurrence is a comparison, not a write).
    /// </summary>
    /// <param name="code">Token text with comments and string contents removed.</param>
    /// <param name="member">The member name, for example <c>.Value2</c>.</param>
    /// <returns><see langword="true"/> when an assignment is present.</returns>
    private static bool ContainsAssignment(string code, string member)
    {
        var needle = member + "=";
        var index = code.IndexOf(needle, StringComparison.Ordinal);
        while (index >= 0)
        {
            var after = index + needle.Length;
            if (after >= code.Length || code[after] != '=')
            {
                return true;
            }

            index = code.IndexOf(needle, after, StringComparison.Ordinal);
        }

        return false;
    }

    /// <summary>
    /// Returns the earliest index of any pattern, or -1 when none is present.
    /// </summary>
    /// <param name="code">Token text with comments and string contents removed.</param>
    /// <param name="patterns">Ordinal substrings to search for.</param>
    /// <returns>The earliest match index, or -1.</returns>
    private static int FirstPatternIndex(string code, string[] patterns)
    {
        var earliest = -1;
        foreach (var pattern in patterns)
        {
            var index = code.IndexOf(pattern, StringComparison.Ordinal);
            if (index >= 0 && (earliest < 0 || index < earliest))
            {
                earliest = index;
            }
        }

        return earliest;
    }

    /// <summary>
    /// Returns the index of the first assignment to a member, or -1 when the member is
    /// only ever compared.
    /// </summary>
    /// <param name="code">Token text with comments and string contents removed.</param>
    /// <param name="member">The member name, for example <c>.Value2</c>.</param>
    /// <returns>The index of the first assignment, or -1.</returns>
    /// <remarks>
    /// The index analogue of <see cref="ContainsAssignment"/>. The ordering rule compares
    /// a protection read against the first mutation, so an index a COMPARISON could
    /// produce would let a file whose first "mutation" is a comparison report a spurious
    /// guard-ordering violation -- and, in the other direction, would let a real
    /// assignment hide behind an earlier comparison and be excused.
    /// </remarks>
    private static int FirstAssignmentIndex(string code, string member)
    {
        var needle = member + "=";
        var index = code.IndexOf(needle, StringComparison.Ordinal);
        while (index >= 0)
        {
            var after = index + needle.Length;
            if (after >= code.Length || code[after] != '=')
            {
                return index;
            }

            index = code.IndexOf(needle, after, StringComparison.Ordinal);
        }

        return -1;
    }

    /// <summary>
    /// Returns the index of the first data-mutation shape in the token text, or
    /// <see cref="int.MaxValue"/> when there is none.
    /// </summary>
    /// <param name="code">Token text with comments and string contents removed.</param>
    /// <returns>The index of the first mutation, or <see cref="int.MaxValue"/>.</returns>
    /// <remarks>
    /// The assignment-only members are located with the same equality exclusion
    /// <see cref="ContainsMutationShape"/> uses, so "is there a mutation?" and "where
    /// is the first one?" cannot disagree -- which is what stops a comparison being
    /// reported as the mutation the guard-ordering rule is measured against.
    /// </remarks>
    private static int FirstMutationIndex(string code)
    {
        var earliest = int.MaxValue;

        foreach (string member in AssignedMutationMembers)
        {
            int index = FirstAssignmentIndex(code, member);
            if (index >= 0 && index < earliest)
            {
                earliest = index;
            }
        }

        foreach (var pattern in DataMutationPatterns)
        {
            var index = code.IndexOf(pattern, StringComparison.Ordinal);
            if (index >= 0 && index < earliest)
            {
                earliest = index;
            }
        }

        return earliest;
    }

    /// <summary>
    /// Strips comments, string contents, and whitespace from a source file:
    /// the remaining concatenated token text is what every rule matches
    /// against, so documentation and message text cannot influence a verdict.
    /// </summary>
    /// <param name="source">The C# source text.</param>
    /// <returns>The concatenated token text.</returns>
    private static string CodeOnly(string source) =>
        TokenText(CSharpSyntaxTree.ParseText(source).GetRoot());

    /// <summary>
    /// Concatenates the token text of a syntax node, replacing literal tokens
    /// with a placeholder so their contents are ignored.
    /// </summary>
    /// <param name="node">The node to flatten.</param>
    /// <returns>The concatenated token text.</returns>
    private static string TokenText(SyntaxNode node)
    {
        var builder = new StringBuilder();
        foreach (var token in node.DescendantTokens())
        {
            builder.Append(
                token.IsKind(SyntaxKind.StringLiteralToken)
                    || token.IsKind(SyntaxKind.InterpolatedStringTextToken)
                    || token.IsKind(SyntaxKind.CharacterLiteralToken)
                    ? "\"literal\""
                    : token.Text);
        }

        return builder.ToString();
    }

    /// <summary>
    /// Builds the checker's file-set shape from inline test sources.
    /// </summary>
    /// <param name="files">Repo-relative path and source pairs.</param>
    /// <returns>Repo-relative path → source text.</returns>
    private static Dictionary<string, string> Sources(params (string Path, string Source)[] files)
    {
        var sources = new Dictionary<string, string>(StringComparer.Ordinal);
        foreach (var (path, source) in files)
        {
            sources[path] = source;
        }

        return sources;
    }

    /// <summary>
    /// The declared read order for the shape-writer partial family.
    /// </summary>
    /// <remarks>
    /// <para>
    /// The classification and ordering rules below are written per adapter, not per file. A
    /// type split across partial files is still one adapter with one entry point, so its
    /// parts are concatenated under the primary path before the rules run. Without this a
    /// split would register the mutating half separately and could never satisfy "the guard
    /// read precedes the first mutation": the guard lives in the entry point's part, while
    /// the writes live in another.
    /// </para>
    /// <para>
    /// The order is declared rather than alphabetical because the order rule compares text
    /// positions. <c>Creation</c> holds <c>Create</c>, the registered entry method, so it
    /// must be read directly after the primary: an alphabetical read puts the appearance
    /// writes first and the guard read last, which fails the rule for a code order that is
    /// actually correct. An undeclared part fails the scan by name, so adding a partial
    /// file is a deliberate act rather than a silent loss of coverage.
    /// </para>
    /// </remarks>
    private static readonly string[] ShapeWriterPartOrder =
    [
        "ExcelShapeWriter.cs",
        "ExcelShapeWriter.Creation.cs",
        "ExcelShapeWriter.Update.cs",
        "ExcelShapeWriter.Identity.cs",
        "ExcelShapeWriter.Geometry.cs",
        "ExcelShapeWriter.Ownership.cs",
        "ExcelShapeWriter.Placement.cs",
        "ExcelShapeWriter.Host.cs",
        "ExcelShapeWriter.Appearance.cs",
        "ExcelShapeWriter.Text.cs",
    ];

    /// <summary>
    /// Reads every Office adapter source, keyed by its repo-relative path with
    /// forward slashes. The shape writer's partial family is folded, in the declared
    /// order, into its primary file.
    /// </summary>
    /// <returns>Repo-relative path → source text.</returns>
    private static Dictionary<string, string> ReadOfficeSources()
    {
        var directory = Path.Combine(LocateRepoRoot(), "src", "GanttCreator.Office");
        var files = Directory.GetFiles(directory, "*.cs")
            .ToDictionary(
                file => Path.GetFileName(file),
                File.ReadAllText,
                StringComparer.Ordinal);
        var sources = new Dictionary<string, string>(StringComparer.Ordinal);

        string primary = ShapeWriterPartOrder[0];
        foreach (string part in ShapeWriterPartOrder)
        {
            if (!files.ContainsKey(part))
            {
                throw new InvalidOperationException(
                    $"The declared shape-writer part {part} is missing from {OfficeSourceDirectory}.");
            }
        }

        foreach (string name in files.Keys)
        {
            if (name.StartsWith("ExcelShapeWriter.", StringComparison.Ordinal)
                && !ShapeWriterPartOrder.Contains(name, StringComparer.Ordinal))
            {
                throw new InvalidOperationException(
                    $"The shape-writer part {name} is not declared in ShapeWriterPartOrder.");
            }
        }

        sources[OfficeSourceDirectory + "/" + primary] = string.Join(
            Environment.NewLine,
            ShapeWriterPartOrder.Select(part => files[part]));

        // File-health refactor: the workbook initialiser is likewise one adapter
        // split across partial files, with the guard-first entry point (Initialise)
        // in the primary part. Fold its parts under the primary path in declared
        // order (primary first, so the guard read precedes every write), and fail
        // by name on an undeclared part, exactly as for the shape writer above.
        string[] initialiserPartOrder =
        [
            "ExcelWorkbookInitialiser.cs",
            "ExcelWorkbookInitialiser.TargetSelection.cs",
            "ExcelWorkbookInitialiser.TableCreation.cs",
            "ExcelWorkbookInitialiser.Rollback.cs",
        ];
        foreach (string part in initialiserPartOrder)
        {
            if (!files.ContainsKey(part))
            {
                throw new InvalidOperationException(
                    $"The declared workbook-initialiser part {part} is missing from {OfficeSourceDirectory}.");
            }
        }

        foreach (string name in files.Keys)
        {
            if (name.StartsWith("ExcelWorkbookInitialiser.", StringComparison.Ordinal)
                && !initialiserPartOrder.Contains(name, StringComparer.Ordinal))
            {
                throw new InvalidOperationException(
                    $"The workbook-initialiser part {name} is not declared in the initialiser part order.");
            }
        }

        sources[OfficeSourceDirectory + "/" + initialiserPartOrder[0]] = string.Join(
            Environment.NewLine,
            initialiserPartOrder.Select(part => files[part]));

        // File-health refactor: the row inserter is likewise one adapter split
        // across partial files, with the guard-first entry point (Insert) in the
        // primary part. Fold its parts under the primary path in declared order
        // (primary first), failing by name on an undeclared part.
        string[] inserterPartOrder =
        [
            "ExcelGanttRowInserter.cs",
            "ExcelGanttRowInserter.ParentDecision.cs",
            "ExcelGanttRowInserter.BatchAppend.cs",
        ];
        foreach (string part in inserterPartOrder)
        {
            if (!files.ContainsKey(part))
            {
                throw new InvalidOperationException(
                    $"The declared row-inserter part {part} is missing from {OfficeSourceDirectory}.");
            }
        }

        foreach (string name in files.Keys)
        {
            if (name.StartsWith("ExcelGanttRowInserter.", StringComparison.Ordinal)
                && !inserterPartOrder.Contains(name, StringComparer.Ordinal))
            {
                throw new InvalidOperationException(
                    $"The row-inserter part {name} is not declared in the inserter part order.");
            }
        }

        sources[OfficeSourceDirectory + "/" + inserterPartOrder[0]] = string.Join(
            Environment.NewLine,
            inserterPartOrder.Select(part => files[part]));

        // File-health refactor: the catalogue writer is likewise one adapter
        // split across partial files, with the guard-first entry point (Write)
        // in the primary part. Fold its parts under the primary path in declared
        // order (primary first), failing by name on an undeclared part.
        string[] writerPartOrder =
        [
            "ExcelConfigCatalogueWriter.cs",
            "ExcelConfigCatalogueWriter.Snapshots.cs",
            "ExcelConfigCatalogueWriter.Tables.cs",
        ];
        foreach (string part in writerPartOrder)
        {
            if (!files.ContainsKey(part))
            {
                throw new InvalidOperationException(
                    $"The declared catalogue-writer part {part} is missing from {OfficeSourceDirectory}.");
            }
        }

        foreach (string name in files.Keys)
        {
            if (name.StartsWith("ExcelConfigCatalogueWriter.", StringComparison.Ordinal)
                && !writerPartOrder.Contains(name, StringComparer.Ordinal))
            {
                throw new InvalidOperationException(
                    $"The catalogue-writer part {name} is not declared in the writer part order.");
            }
        }

        sources[OfficeSourceDirectory + "/" + writerPartOrder[0]] = string.Join(
            Environment.NewLine,
            writerPartOrder.Select(part => files[part]));

        // File-health refactor: the workbook recovery adapter is likewise one
        // adapter split across partial files, with the guard-first entry point
        // (Recover) in the primary part. Fold its parts under the primary path
        // in declared order (primary first), failing by name on an undeclared part.
        string[] recoveryPartOrder =
        [
            "ExcelWorkbookRecovery.cs",
            "ExcelWorkbookRecovery.Inspect.cs",
            "ExcelWorkbookRecovery.Apply.cs",
        ];
        foreach (string part in recoveryPartOrder)
        {
            if (!files.ContainsKey(part))
            {
                throw new InvalidOperationException(
                    $"The declared workbook-recovery part {part} is missing from {OfficeSourceDirectory}.");
            }
        }

        foreach (string name in files.Keys)
        {
            if (name.StartsWith("ExcelWorkbookRecovery.", StringComparison.Ordinal)
                && !recoveryPartOrder.Contains(name, StringComparer.Ordinal))
            {
                throw new InvalidOperationException(
                    $"The workbook-recovery part {name} is not declared in the recovery part order.");
            }
        }

        sources[OfficeSourceDirectory + "/" + recoveryPartOrder[0]] = string.Join(
            Environment.NewLine,
            recoveryPartOrder.Select(part => files[part]));

        foreach (var file in files)
        {
            if (ShapeWriterPartOrder.Contains(file.Key, StringComparer.Ordinal)
                || initialiserPartOrder.Contains(file.Key, StringComparer.Ordinal)
                || inserterPartOrder.Contains(file.Key, StringComparer.Ordinal)
                || writerPartOrder.Contains(file.Key, StringComparer.Ordinal)
                || recoveryPartOrder.Contains(file.Key, StringComparer.Ordinal))
            {
                continue;
            }

            sources[OfficeSourceDirectory + "/" + file.Key] = file.Value;
        }

        return sources;
    }

    /// <summary>
    /// Walks up from the test binary until the repository root (the directory
    /// holding <c>GanttCreator.slnx</c>).
    /// </summary>
    /// <returns>The absolute repository root path.</returns>
    private static string LocateRepoRoot()
    {
        var dir = new DirectoryInfo(Path.GetDirectoryName(typeof(ProtectionGuardFirstTests).Assembly.Location)!);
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

    /// <summary>
    /// Locates a repository file by walking up from the test binary until the
    /// repository root (the directory holding <c>GanttCreator.slnx</c>).
    /// </summary>
    /// <param name="relativePath">Repo-relative path with forward slashes.</param>
    /// <returns>The absolute path.</returns>
    private static string LocateRepoFile(string relativePath)
    {
        var candidate = Path.Combine(
            LocateRepoRoot(),
            relativePath.Replace('/', Path.DirectorySeparatorChar));
        if (File.Exists(candidate))
        {
            return candidate;
        }

        throw new DirectoryNotFoundException($"Could not locate '{relativePath}' from the test binary.");
    }
}
