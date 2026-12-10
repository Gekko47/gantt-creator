// artifact-source: verify-quick.ps1 -> 'build Release -warnaserror'
// The completeness check loads the sibling test assemblies from their own
// tests/<project>/bin/<configuration> output; the gate's Release build step produces them.
using System.Reflection;

namespace GanttCreator.Office.ContractTests;

/// <summary>
/// R9.7 completeness guard over the committed 29-row crash-recovery stage x failure matrix
/// in <c>docs/work-items/R9.7-crash-recovery-matrix.md</c>.
/// </summary>
/// <remarks>
/// <para>
/// The matrix is code-owned data here. Every row names the owning suite's test(s) exactly as
/// the guide cites them, and every citation is resolved by reflection against the built test
/// assemblies: a renamed or removed test fails the check rather than being silently accepted.
/// A row without a citation and without a documented N/A reason is a defect. The three
/// stage-combination N/A cells are data too, with their reasons, so a stray fourth cannot
/// appear unnoticed.
/// </para>
/// <para>
/// <b>Why sibling test assemblies are loaded by path.</b> The Office contract-test project has
/// no reference to the Raster, AddIn, Architecture or Office-integration test projects, and it
/// must not gain one: a test project referencing four other test projects would invert the
/// project boundary and pull four independent test hosts into this build. The repository
/// already locates a sibling build output by path in <c>PortHygieneTests</c> and
/// <c>PowerPointAdapterHygieneTests</c>; this file follows the same rule. The gate builds the
/// whole solution before running any test project (<c>scripts/build-release.ps1</c> then
/// <c>scripts/test-non-office.ps1</c>), so every sibling assembly exists when this suite runs.
/// </para>
/// <para>
/// <b>This file proves coverage by citation; it does not re-run the cited suites.</b> The live
/// host-specific rows are in <c>ExportCrashRecoveryMatrixTests</c> in the Office integration
/// project.
/// </para>
/// </remarks>
public sealed class CrashRecoveryMatrixCompletenessTests
{
    private const string _contractAssembly = "GanttCreator.Office.ContractTests";
    private const string _rasterAssembly = "GanttCreator.Raster.Tests";
    private const string _addInAssembly = "GanttCreator.AddIn.Tests";
    private const string _architectureAssembly = "GanttCreator.Architecture.Tests";
    private const string _integrationAssembly = "GanttCreator.Office.IntegrationTests";

    /// <summary>Every stage the matrix must cover, in guide order.</summary>
    private static readonly string[] _requiredStages =
    [
        "Staging create",
        "Composition",
        "Grouping",
        "Clipboard copy",
        "PowerPoint attach",
        "PowerPoint paste",
        "Raster render",
        "PNG encode",
        "PNG metadata",
        "Atomic write",
        "File dialog",
        "Application state",
        "Protected target",
        "Missing target",
        "Invalid bounds",
    ];

    /// <summary>The closed failure-class vocabulary the 29 rows must each use exactly once.</summary>
    private enum FailureClass
    {
        HostRefusal,
        HostException,
        VerificationFailure,
        CleanupRefusal,
        ClipboardBusy,
        MissingPayloadFormat,
        CopyRefusal,
        InvalidResult,
        MissingResource,
        Cancellation,
        InvalidInput,
        IoFailure,
        LockedTarget,
        PermissionDenied,
        InvalidPath,
        ValidationRejection,
        UserCancellation,
        StateFailure,
        Protection,
        MissingTarget,
        InvalidBounds,
    }

    /// <summary>One row of the committed matrix.</summary>
    /// <param name="Id">The guide's row number, 1-29.</param>
    /// <param name="Stage">The matrix's stage column.</param>
    /// <param name="Class">The closed failure class this row proves.</param>
    /// <param name="Failure">The injected failure, copied from the guide.</param>
    /// <param name="ExpectedOutcome">The typed outcome, copied from the guide.</param>
    /// <param name="Citations">
    /// The owning test(s) as <c>Type.Method</c> or a bare <c>Type</c> for a suite-level citation.
    /// </param>
    /// <param name="NaReason">The documented reason when a row is N/A instead of testable.</param>
    private sealed record MatrixRow(
        int Id,
        string Stage,
        FailureClass Class,
        string Failure,
        string ExpectedOutcome,
        IReadOnlyList<string> Citations,
        string? NaReason = null);

    /// <summary>One stage-combination that cannot occur, with the guide's reason.</summary>
    private sealed record NaCell(string Stage, string OtherStage, string Reason);

    /// <summary>
    /// The 29 rows of <c>docs/work-items/R9.7-crash-recovery-matrix.md</c>, in guide order.
    /// </summary>
    private static readonly MatrixRow[] _matrix =
    [
        new(1, "Staging create", FailureClass.HostRefusal,
            "host refuses AddShape",
            "StagingLifecycleRefusal; composer cleanup",
            ["StagingLifecycleTests.A_mid_composition_create_refusal_is_cleaned_up_by_the_composer"]),
        new(2, "Staging create", FailureClass.HostException,
            "create throws",
            "same, exception rethrown after cleanup",
            ["StagingLifecycleTests.A_throwing_composer_create_cleans_up_through_the_composer_and_rethrows"]),
        new(3, "Composition", FailureClass.HostException,
            "ownership scan throws",
            "refusal; application state restored",
            ["StagingLifecycleTests.A_throwing_ownership_scan_still_restores_application_state"]),
        new(4, "Composition", FailureClass.CleanupRefusal,
            "create refusal + cleanup refusal",
            "residue reported, never success",
            ["StagingLifecycleTests.A_create_refusal_with_a_failed_composer_cleanup_is_reported_as_residue"]),
        new(5, "Grouping", FailureClass.HostRefusal,
            "group refuses",
            "children deleted in reverse order",
            ["StagingLifecycleTests.A_grouping_refusal_cleans_up_the_children_in_reverse_order"]),
        new(6, "Grouping", FailureClass.VerificationFailure,
            "verification fails",
            "state restored, children cleaned",
            ["StagingLifecycleTests.A_group_verification_failure_restores_then_cleans_up_the_children"]),
        new(7, "Clipboard copy", FailureClass.ClipboardBusy,
            "clipboard busy / COM busy",
            "zero residue, state restored",
            ["StagingLifecycleTests.A_busy_clipboard_leaves_zero_residue_and_restores_state"]),
        new(8, "Clipboard copy", FailureClass.MissingPayloadFormat,
            "missing drawing format",
            "zero residue, state restored",
            ["StagingLifecycleTests.A_missing_drawing_format_leaves_zero_residue_and_restores_state"]),
        new(9, "Clipboard copy", FailureClass.HostException,
            "copy seam throws",
            "cleanup + state restore",
            ["StagingLifecycleTests.A_throwing_copy_seam_still_cleans_up_and_restores_state"]),
        new(10, "Clipboard copy", FailureClass.CopyRefusal,
            "copy refused",
            "reported + cleaned",
            ["StagingLifecycleTests.A_copy_refusal_is_reported_and_cleaned_up"]),
        new(11, "PowerPoint attach", FailureClass.HostRefusal,
            "host refuses Presentations.Add / attach",
            "typed transfer failure; no presentation saved",
            ["PowerPointTransferAdapterTests", "PowerPointTransferFailureMapperTests"]),
        new(12, "PowerPoint paste", FailureClass.HostRefusal,
            "PasteSpecial refuses / COM busy",
            "typed failure; residue cleanup",
            ["PowerPointPasteStageTests", "PowerPointPasteResidueCleanupTests"]),
        new(13, "PowerPoint paste", FailureClass.InvalidResult,
            "returned shape range invalid",
            "typed failure, never success",
            ["PowerPointPasteStageTests"]),
        new(14, "Raster render", FailureClass.MissingResource,
            "pinned font missing / invalid scene",
            "PinnedFontException / ArgumentException; nothing written",
            [
                "ExportPngCommandTests.Run_refuses_the_render_when_the_pinned_faces_are_missing",
                "SceneRasterTextRefusalTests",
            ]),
        new(15, "Raster render", FailureClass.Cancellation,
            "cancel / deadline",
            "OperationAbortedException; no result",
            [
                "RasterRenderSessionTests.Cancellation_at_each_chunk_disposes_the_bitmap_and_returns_no_result",
                "RasterRenderSessionTests.Deadline_before_the_final_chunk_returns_no_result",
                "ExportPngChunkedTests.Cancelling_after_two_chunks_produces_the_silent_cancelled_outcome",
            ]),
        new(16, "PNG encode", FailureClass.InvalidInput,
            "encoder is handed a null render result (it refuses before producing bytes)",
            "ArgumentNullException; no write",
            ["PngMetadataTests.Encode_rejects_a_null_result"]),
        new(17, "PNG metadata", FailureClass.InvalidResult,
            "wrong dimensions / density / unit",
            "ValidationFailed; temp deleted",
            ["PngFileValidatorTests", "PngMetadataTests"]),
        new(18, "Atomic write", FailureClass.IoFailure,
            "mid-write I/O failure",
            "WriteFailed; no target; temp deleted",
            ["AtomicPngFileWriterTests.A_mid_write_failure_leaves_no_target_and_cleans_the_temp"]),
        new(19, "Atomic write", FailureClass.LockedTarget,
            "locked target",
            "LockedTarget; target unchanged",
            ["AtomicPngFileWriterTests.A_locked_target_is_refused_as_locked_and_left_unchanged"]),
        new(20, "Atomic write", FailureClass.PermissionDenied,
            "read-only target",
            "UnwritablePath; target unchanged",
            ["AtomicPngFileWriterTests.A_read_only_target_is_refused_as_unwritable_and_left_unchanged"]),
        new(21, "Atomic write", FailureClass.InvalidPath,
            "invalid path / parent is a file",
            "UnwritablePath",
            [
                "AtomicPngFileWriterTests.An_invalid_path_is_refused_as_unwritable",
                "AtomicPngFileWriterTests.A_parent_that_is_a_file_is_refused_as_unwritable",
            ]),
        new(22, "Atomic write", FailureClass.ValidationRejection,
            "validator rejects bytes",
            "ValidationFailed; no target",
            ["AtomicPngFileWriterTests.Validator_rejecting_bytes_leave_no_target_and_clean_the_temp"]),
        new(23, "Atomic write", FailureClass.CleanupRefusal,
            "temp delete fails",
            "typed refusal stands, never success",
            ["AtomicPngFileWriterTests.A_temp_delete_failure_does_not_replace_the_typed_refusal"]),
        new(24, "Atomic write", FailureClass.Cancellation,
            "cancel / deadline before replace",
            "Cancelled / DeadlineExceeded; target unchanged",
            [
                "AtomicPngFileWriterTests.A_cancel_at_the_before_checkpoint_leaves_an_existing_target_unchanged_and_no_temp",
                "AtomicPngFileWriterTests.A_deadline_before_replace_leaves_the_target_unchanged",
            ]),
        new(25, "File dialog", FailureClass.UserCancellation,
            "user cancels",
            "silent CancelledOutcome; no render/write",
            ["ExportPngCommandTests.Run_treats_a_cancelled_dialog_as_silence"]),
        new(26, "Application state", FailureClass.StateFailure,
            "each setting write/restore fails",
            "restore attempted; typed technical record",
            [
                "ApplicationStateScopeIntegrationTests",
                "StagingLifecycleTests.A_state_scope_member_failure_never_leaves_a_staged_shape",
            ]),
        new(27, "Protected target", FailureClass.Protection,
            "sheet/workbook protected",
            "typed refusal before mutation",
            [
                "ProtectionGuardFirstTests.Registered_mutating_adapters_consult_protection_before_their_first_mutation",
                "ExcelShapeWriterDepthTests.Every_entry_point_reports_target_protected_when_the_active_sheet_is_protected",
                "InitialiseSheetIntegrationTests",
                "AddRowIntegrationTests",
            ]),
        new(28, "Missing target", FailureClass.MissingTarget,
            "no chart/table/PowerPoint slide",
            "typed refusal before mutation",
            [
                "PowerPointTargetDecisionIntegrationTests",
                "ExportPngCommandTests.Run_reports_a_preflight_refusal_and_stops",
            ]),
        new(29, "Invalid bounds", FailureClass.InvalidBounds,
            "non-finite / over-budget composition",
            "DimensionsRefused / BoundsRefused",
            ["ExportPngCommandTests.Run_refuses_an_over_budget_composition_before_the_dialog"]),
    ];

    /// <summary>The three stage combinations the guide records as N/A, with their reasons.</summary>
    private static readonly NaCell[] _naCells =
    [
        new("Raster render", "PowerPoint paste", "The raster renderer is not in the PowerPoint transfer path."),
        new("PNG encode", "Staging create", "The staging path produces shapes, not PNG bytes."),
        new("Clipboard copy", "Atomic write", "The clipboard target never writes a file; the file target never touches the clipboard."),
    ];

    /// <summary>
    /// The explicit type map the reflection resolver uses: every test type the matrix cites,
    /// with the assembly that owns it. A new citation must add its type here, which is the
    /// point at which an owner decides which suite owns the row.
    /// </summary>
    private static readonly Dictionary<string, TestType> _testTypes =
        new(StringComparer.Ordinal)
        {
            ["StagingLifecycleTests"] = new(_contractAssembly, "GanttCreator.Office.ContractTests.StagingLifecycleTests"),
            ["PowerPointTransferAdapterTests"] = new(_contractAssembly, "GanttCreator.Office.ContractTests.PowerPointTransferAdapterTests"),
            ["PowerPointTransferFailureMapperTests"] = new(_contractAssembly, "GanttCreator.Office.ContractTests.PowerPointTransferFailureMapperTests"),
            ["PowerPointPasteStageTests"] = new(_contractAssembly, "GanttCreator.Office.ContractTests.PowerPointPasteStageTests"),
            ["PowerPointPasteResidueCleanupTests"] = new(_contractAssembly, "GanttCreator.Office.ContractTests.PowerPointPasteResidueCleanupTests"),
            ["ExcelShapeWriterDepthTests"] = new(_contractAssembly, "GanttCreator.Office.ContractTests.ExcelShapeWriterDepthTests"),
            ["AtomicPngFileWriterTests"] = new(_rasterAssembly, "GanttCreator.Raster.Tests.AtomicPngFileWriterTests"),
            ["PngFileValidatorTests"] = new(_rasterAssembly, "GanttCreator.Raster.Tests.PngFileValidatorTests"),
            ["PngMetadataTests"] = new(_rasterAssembly, "GanttCreator.Raster.Tests.PngMetadataTests"),
            ["SceneRasterTextRefusalTests"] = new(_rasterAssembly, "GanttCreator.Raster.Tests.SceneRasterTextRefusalTests"),
            ["RasterRenderSessionTests"] = new(_rasterAssembly, "GanttCreator.Raster.Tests.RasterRenderSessionTests"),
            ["ExportPngCommandTests"] = new(_addInAssembly, "GanttCreator.AddIn.Tests.ExportPngCommandTests"),
            ["ExportPngChunkedTests"] = new(_addInAssembly, "GanttCreator.AddIn.Tests.ExportPngChunkedTests"),
            ["ProtectionGuardFirstTests"] = new(_architectureAssembly, "GanttCreator.Architecture.Tests.ProtectionGuardFirstTests"),
            ["ApplicationStateScopeIntegrationTests"] = new(_integrationAssembly, "GanttCreator.Office.IntegrationTests.ApplicationStateScopeIntegrationTests"),
            ["InitialiseSheetIntegrationTests"] = new(_integrationAssembly, "GanttCreator.Office.IntegrationTests.InitialiseSheetIntegrationTests"),
            ["AddRowIntegrationTests"] = new(_integrationAssembly, "GanttCreator.Office.IntegrationTests.AddRowIntegrationTests"),
            ["PowerPointTargetDecisionIntegrationTests"] = new(_integrationAssembly, "GanttCreator.Office.IntegrationTests.PowerPointTargetDecisionIntegrationTests"),
        };

    private static readonly Dictionary<string, Assembly> _loadedAssemblies = new(StringComparer.Ordinal);

    /// <summary>One type the citation map knows: its assembly and its full type name.</summary>
    private sealed record TestType(string AssemblyName, string FullName);

    /// <summary>
    /// Every row has a resolvable owning test or a documented N/A reason, and every citation
    /// names a real test method (or a class with at least one test method).
    /// </summary>
    [Fact]
    public void Every_matrix_row_has_a_test_or_a_documented_na()
    {
        List<string> problems = FindCitationProblems(_matrix);

        Assert.True(
            problems.Count == 0,
            "The crash-recovery matrix has unresolved cells:" + Environment.NewLine
                + string.Join(Environment.NewLine, problems));

        Assert.Equal(29, _matrix.Length);
        Assert.Equal(Enumerable.Range(1, 29), _matrix.Select(row => row.Id));
        Assert.All(_matrix, row => Assert.True(
            row.Citations.Count > 0,
            $"Row {row.Id} carries no citation even though the guide cites a suite."));

        Assert.Equal(3, _naCells.Length);
        Assert.All(_naCells, cell =>
        {
            Assert.Contains(cell.Stage, _requiredStages);
            Assert.Contains(cell.OtherStage, _requiredStages);
            Assert.False(string.IsNullOrWhiteSpace(cell.Reason));
        });
    }

    /// <summary>Every stage named by the matrix appears at least once, and no stranger appears.</summary>
    [Fact]
    public void Every_stage_appears_in_the_matrix()
    {
        string[] present = [.. _matrix.Select(row => row.Stage).Distinct(StringComparer.Ordinal)];
        string[] missing = [.. _requiredStages.Where(
            stage => !present.Contains(stage, StringComparer.Ordinal))];
        string[] unexpected = [.. present.Where(
            stage => !_requiredStages.Contains(stage, StringComparer.Ordinal))];

        Assert.True(
            missing.Length == 0 && unexpected.Length == 0,
            "Matrix stage drift. Missing: [" + string.Join(", ", missing)
                + "]. Unexpected: [" + string.Join(", ", unexpected) + "].");
    }

    /// <summary>Every failure class in the closed vocabulary appears at least once.</summary>
    [Fact]
    public void Every_failure_class_appears_at_least_once()
    {
        HashSet<FailureClass> present = [.. _matrix.Select(row => row.Class)];
        FailureClass[] missing = [.. Enum.GetValues<FailureClass>().Where(value => !present.Contains(value))];

        Assert.True(
            missing.Length == 0,
            "Failure classes missing from the matrix: " + string.Join(", ", missing) + ".");
    }

    /// <summary>
    /// The checker is not vacuous: a planted row with no citation, an unknown type, an unknown
    /// method and a blank N/A reason each fails it and names the planted row.
    /// </summary>
    [Fact]
    public void A_planted_missing_row_fails_the_completeness_check()
    {
        MatrixRow noCitation = new(
            30,
            "Staging create",
            FailureClass.HostRefusal,
            "planted: no citation",
            "none",
            []);
        Assert.Contains(
            FindCitationProblems([.. _matrix, noCitation]),
            problem => problem.Contains("Row 30", StringComparison.Ordinal)
                && problem.Contains("no cited test", StringComparison.Ordinal));

        MatrixRow unknownType = noCitation with
        {
            Id = 31,
            Citations = ["PlantedMissingTests.A_case"],
        };
        Assert.Contains(
            FindCitationProblems([.. _matrix, unknownType]),
            problem => problem.Contains("Row 31", StringComparison.Ordinal)
                && problem.Contains("unknown test type", StringComparison.Ordinal));

        MatrixRow unknownMethod = noCitation with
        {
            Id = 32,
            Citations = ["StagingLifecycleTests.A_planted_method_that_does_not_exist"],
        };
        Assert.Contains(
            FindCitationProblems([.. _matrix, unknownMethod]),
            problem => problem.Contains("Row 32", StringComparison.Ordinal)
                && problem.Contains("does not exist", StringComparison.Ordinal));

        MatrixRow blankNa = noCitation with
        {
            Id = 33,
            Citations = [],
            NaReason = "   ",
        };
        Assert.Contains(
            FindCitationProblems([.. _matrix, blankNa]),
            problem => problem.Contains("Row 33", StringComparison.Ordinal)
                && problem.Contains("no documented N/A reason", StringComparison.Ordinal));
    }

    /// <summary>Resolves every row's citations and returns one message per problem.</summary>
    /// <param name="rows">The rows to check; the planted controls supply a deliberately bad row.</param>
    /// <returns>An empty list when every row is complete and every citation resolves.</returns>
    private static List<string> FindCitationProblems(IReadOnlyList<MatrixRow> rows)
    {
        List<string> problems = [];
        foreach (MatrixRow row in rows)
        {
            bool hasDocumentedNa = !string.IsNullOrWhiteSpace(row.NaReason);
            if (row.Citations.Count == 0)
            {
                if (!hasDocumentedNa)
                {
                    problems.Add(
                        $"Row {row.Id} ({row.Stage} x {row.Failure}) has no cited test and no documented N/A reason.");
                }

                continue;
            }

            if (hasDocumentedNa)
            {
                problems.Add(
                    $"Row {row.Id} ({row.Stage} x {row.Failure}) is both cited and marked N/A; choose one.");
            }

            foreach (string citation in row.Citations)
            {
                string? problem = ResolveCitation(citation);
                if (problem is not null)
                {
                    problems.Add($"Row {row.Id}: {problem}");
                }
            }
        }

        return problems;
    }

    /// <summary>Resolves one <c>Type.Method</c> or <c>Type</c> citation.</summary>
    /// <param name="citation">The citation text from the matrix row.</param>
    /// <returns>A problem message, or <see langword="null"/> when the citation resolves.</returns>
    private static string? ResolveCitation(string citation)
    {
        int separator = citation.IndexOf('.', StringComparison.Ordinal);
        string typeName = separator < 0 ? citation : citation[..separator];
        string? methodName = separator < 0 ? null : citation[(separator + 1)..];

        if (!_testTypes.TryGetValue(typeName, out TestType? testType))
        {
            return $"citation '{citation}' names unknown test type '{typeName}'.";
        }

        Type? type;
        try
        {
            type = LoadTestAssembly(testType.AssemblyName)
                .GetType(testType.FullName, throwOnError: false);
        }
        catch (Exception exception) when (
            exception is IOException or BadImageFormatException or FileNotFoundException)
        {
            return $"citation '{citation}' could not load '{testType.AssemblyName}' "
                + $"(build the solution first): {exception.Message}";
        }

        if (type is null)
        {
            return $"citation '{citation}' names type '{testType.FullName}' that does not exist "
                + $"in '{testType.AssemblyName}'.";
        }

        if (methodName is null)
        {
            return HasTestMethod(type)
                ? null
                : $"citation '{citation}' names '{testType.FullName}', which has no [Fact]/[Theory] method.";
        }

        MethodInfo? method = type.GetMethod(
            methodName,
            BindingFlags.Public | BindingFlags.NonPublic | BindingFlags.Instance | BindingFlags.Static);

        return method is null
            ? $"citation '{citation}' names method '{methodName}' that does not exist on "
                + $"'{testType.FullName}'."
            : HasTestAttribute(method)
                ? null
                : $"citation '{citation}' names method '{methodName}' on '{testType.FullName}' "
                    + "but it has no [Fact]/[Theory] attribute.";
    }

    private static bool HasTestMethod(Type type) =>
        type.GetMethods(BindingFlags.Public | BindingFlags.NonPublic | BindingFlags.Instance | BindingFlags.Static)
            .Any(HasTestAttribute);

    private static bool HasTestAttribute(MethodInfo method) =>
        method.GetCustomAttributes(typeof(FactAttribute), inherit: false).Length > 0
        || method.GetCustomAttributes(typeof(TheoryAttribute), inherit: false).Length > 0;

    private static Assembly LoadTestAssembly(string assemblyName)
    {
        if (_loadedAssemblies.TryGetValue(assemblyName, out Assembly? cached))
        {
            return cached;
        }

        Assembly current = typeof(CrashRecoveryMatrixCompletenessTests).Assembly;
        if (string.Equals(current.GetName().Name, assemblyName, StringComparison.Ordinal))
        {
            _loadedAssemblies[assemblyName] = current;
            return current;
        }

        Assembly? alreadyLoaded = AppDomain.CurrentDomain.GetAssemblies()
            .FirstOrDefault(assembly => string.Equals(
                assembly.GetName().Name,
                assemblyName,
                StringComparison.Ordinal));
        if (alreadyLoaded is not null)
        {
            _loadedAssemblies[assemblyName] = alreadyLoaded;
            return alreadyLoaded;
        }

        Assembly loaded = Assembly.LoadFrom(FindSiblingTestAssembly(assemblyName));
        _loadedAssemblies[assemblyName] = loaded;
        return loaded;
    }

    /// <summary>
    /// Locates a sibling test project's build output using the active test configuration, the
    /// same path rule <c>PortHygieneTests</c> uses for a production assembly. The failure names
    /// the missing path so the operator knows to build the solution before running this suite.
    /// </summary>
    private static string FindSiblingTestAssembly(string assemblyName)
    {
        DirectoryInfo? directory = new(
            Path.GetDirectoryName(typeof(CrashRecoveryMatrixCompletenessTests).Assembly.Location)!);
        while (directory is not null
            && !File.Exists(Path.Combine(directory.FullName, "GanttCreator.slnx")))
        {
            directory = directory.Parent;
        }

        if (directory is null)
        {
            throw new FileNotFoundException(
                "Could not locate GanttCreator.slnx from the contract-test output; "
                    + "run the suite from the repository tree.");
        }

        string configuration = ActiveTestConfiguration();
        string projectOutput = Path.Combine(
            directory.FullName,
            "tests",
            assemblyName,
            "bin",
            configuration);

        if (!Directory.Exists(projectOutput))
        {
            throw new FileNotFoundException(
                $"The '{assemblyName}' build output '{projectOutput}' does not exist. "
                    + $"Build the solution in '{configuration}' before running the completeness suite.");
        }

        string? candidate = Directory
            .EnumerateFiles(projectOutput, assemblyName + ".dll", SearchOption.AllDirectories)
            .Where(path => !path.Contains(
                Path.DirectorySeparatorChar + "ref" + Path.DirectorySeparatorChar,
                StringComparison.Ordinal))
            .Where(path => !path.Contains(
                Path.DirectorySeparatorChar + "publish" + Path.DirectorySeparatorChar,
                StringComparison.Ordinal))
            .OrderBy(path => path, StringComparer.Ordinal)
            .FirstOrDefault();

        return candidate ?? throw new FileNotFoundException(
            $"Could not find '{assemblyName}.dll' under '{projectOutput}'. "
                + $"Build the solution in '{configuration}' first.");
    }

    /// <summary>
    /// Names the active build configuration from the test binary's own TFM folder, so a Debug
    /// run cannot be satisfied by a stale Release sibling assembly.
    /// </summary>
    private static string ActiveTestConfiguration()
    {
        DirectoryInfo? directory = new(
            Path.GetDirectoryName(typeof(CrashRecoveryMatrixCompletenessTests).Assembly.Location)!);
        while (directory is not null)
        {
            if (directory.Name.StartsWith("net10.0", StringComparison.Ordinal))
            {
                return directory.Parent?.Name ?? "Release";
            }

            directory = directory.Parent;
        }

        return "Release";
    }
}
