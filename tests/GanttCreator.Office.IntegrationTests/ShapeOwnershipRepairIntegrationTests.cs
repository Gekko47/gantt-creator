using System.Globalization;
using GanttCreator.Core;
using GanttCreator.Core.ConfigIntegrity;
using GanttCreator.Core.Scene;
using GanttCreator.Office;
using Excel = Microsoft.Office.Interop.Excel;
using Xunit.Abstractions;

namespace GanttCreator.Office.IntegrationTests;

/// <summary>
/// R9.4 Option C on the reference host: the live <c>Shape.Copy()</c> proof that freezes the
/// copy-name parser and the copied alternative text, and the end-to-end duplicate repair.
/// </summary>
/// <remarks>
/// <para>
/// The proof is deliberately a copy/paste round trip. <c>Shape.Copy()</c> alone only fills the
/// clipboard; the shape Excel creates on paste is the copy whose name and alternative text the
/// duplicate proof depends on. The recorded name is asserted to be
/// <c>"{survivorName} ({n})"</c> with <c>n >= 2</c>; if the host produces a different form,
/// this test fails and <see cref="ShapeOwnershipClassifier"/>'s parser is corrected to the
/// observed form before the arm is trusted.
/// </para>
/// <para>
/// The repair path here is the same four steps the command performs — check, classify, prove the
/// full outcome, delete through the narrowly scoped port — with the command's confirmation and
/// workbook recovery left out, because those are covered by the host-free command tests. The
/// survivor and every visible cell are asserted unchanged.
/// </para>
/// </remarks>
public class ShapeOwnershipRepairIntegrationTests(ITestOutputHelper output)
{
    private readonly ITestOutputHelper _output = output;

    private static string XllPath => OfficeFixtureTests.ResolvePackedXllPath();

    private static string PrimitiveId => "G-0123456789abcdef0123456789abcde1:bar";

    private static HashSet<string> Scene(params string[] ids) => new(ids, StringComparer.Ordinal);

    private static ShapeOwnershipAssessment Classify(
        ConfigIntegrityCheckOutcome check,
        IReadOnlySet<string> expectedIds) =>
        ShapeOwnershipClassifier.Classify(
            check.ShapeObservations,
            ShapeOwnershipTag.Prefix,
            ShapeOwnershipTag.ForPrimitiveId,
            GanttChartContract.CouldBeOwnedPrimitiveName,
            expectedIds);

    private static Excel.Shape CreateOwnedShape(
        ExcelShapeWriter writer,
        Excel.Worksheet sheet,
        string primitiveId)
    {
        ShapeWriteOutcome created = writer.Create(
            new OfficeShapeRequest(
                primitiveId,
                OfficeShapeKind.Rectangle,
                new OfficeShapeGeometry(Bounds: new RectD(10, 10, 100, 30)),
                ZLayer.ActivityBody));
        Assert.True(created.Succeeded, $"Create refused: {created.Refusal}");
        return sheet.Shapes.Item(primitiveId);
    }

    /// <summary>
    /// Copies an owned shape through the clipboard and returns the shape Excel created, with the
    /// count and name recorded so the copy-name suffix is frozen from the host rather than guessed.
    /// </summary>
    private static Excel.Shape CopyThroughClipboard(
        Excel.Worksheet sheet,
        Excel.Shape survivor,
        ITestOutputHelper output)
    {
        int before = sheet.Shapes.Count;
        survivor.Copy();
        sheet.Paste();
        int after = sheet.Shapes.Count;
        Assert.Equal(before + 1, after);

        Excel.Shape copy = sheet.Shapes.Item(after);
        output.WriteLine("original name      : " + survivor.Name);
        output.WriteLine("copy name          : " + copy.Name);
        output.WriteLine("original alt text  : " + survivor.AlternativeText);
        output.WriteLine("copy alt text      : " + copy.AlternativeText);
        return copy;
    }

    [Trait("Category", "OfficeIntegration")]
    [Fact]
    public async Task The_live_copy_records_the_copy_name_suffix_and_the_copied_alternative_text()
    {
        var fixture = new OfficeFixture();
        fixture.SuppressLeakSignal = true;
        try
        {
            await fixture.InitializeAsync().ConfigureAwait(true);
            Assert.True(fixture.RegisterXll(XllPath), $"Application.RegisterXLL returned false for '{XllPath}'.");

            using var scope = new OfficeFixture.ComScope();
            Excel.Workbook workbook = scope.Track(fixture.CreateWorkbook());
            WorkbookInitialiseOutcome initialised = new ExcelWorkbookInitialiser(fixture.Excel).Initialise();
            Assert.True(initialised.Succeeded, $"Initialise refused: {initialised.Refusal}");
            OfficeFixture.DisableChartProtection(workbook);

            Excel.Worksheet sheet = scope.Track((Excel.Worksheet)workbook.Sheets[GanttWorkbookContract.GanttSheetLabel]);
            var writer = new ExcelShapeWriter(fixture.Excel);
            Excel.Shape survivor = scope.Track(CreateOwnedShape(writer, sheet, PrimitiveId));
            Excel.Shape copy = scope.Track(CopyThroughClipboard(sheet, survivor, _output));

            _output.WriteLine("Excel version      : " + fixture.Excel.Version);
            _output.WriteLine("Excel build        : " + fixture.Excel.Build);

            // Fact 1 the proof depends on: the copy carries the survivor's alternative text
            // verbatim. If this fails, no duplicate is provable and the arm must not ship.
            Assert.Equal(survivor.AlternativeText, copy.AlternativeText);

            // Fact 2: Excel renamed the copy to "<survivorName> (<n>)" with n >= 2. The
            // classifier's parser is frozen to this observed form.
            string expectedPrefix = survivor.Name + " (";
            Assert.StartsWith(expectedPrefix, copy.Name, StringComparison.Ordinal);
            Assert.EndsWith(")", copy.Name, StringComparison.Ordinal);
            string ordinal = copy.Name[expectedPrefix.Length..^1];
            Assert.True(int.TryParse(ordinal, NumberStyles.None, CultureInfo.InvariantCulture, out int n));
            Assert.True(n >= 2, $"Expected a copy ordinal of at least 2, got {n}.");

            copy.Delete();
            survivor.Delete();
        }
        finally
        {
            await fixture.DisposeAsync().ConfigureAwait(true);
        }
    }

    [Trait("Category", "OfficeIntegration")]
    [Fact]
    public async Task A_copied_owned_shape_is_repaired_to_one_survivor_and_the_second_run_is_clean()
    {
        var fixture = new OfficeFixture();
        fixture.SuppressLeakSignal = true;
        try
        {
            await fixture.InitializeAsync().ConfigureAwait(true);
            Assert.True(fixture.RegisterXll(XllPath), $"Application.RegisterXLL returned false for '{XllPath}'.");

            using var scope = new OfficeFixture.ComScope();
            Excel.Workbook workbook = scope.Track(fixture.CreateWorkbook());
            WorkbookInitialiseOutcome initialised = new ExcelWorkbookInitialiser(fixture.Excel).Initialise();
            Assert.True(initialised.Succeeded, $"Initialise refused: {initialised.Refusal}");
            OfficeFixture.DisableChartProtection(workbook);

            Excel.Worksheet sheet = scope.Track((Excel.Worksheet)workbook.Sheets[GanttWorkbookContract.GanttSheetLabel]);
            var writer = new ExcelShapeWriter(fixture.Excel);
            Excel.Shape survivor = scope.Track(CreateOwnedShape(writer, sheet, PrimitiveId));

            // The healthy baseline: visible cells and the survivor's geometry/tag.
            WorksheetSnapshot healthy = WorksheetSnapshotReader.Capture(workbook, scope);

            Excel.Shape copy = scope.Track(CopyThroughClipboard(sheet, survivor, _output));
            string copyName = copy.Name;
            string expectedTag = ShapeOwnershipTag.ForPrimitiveId(PrimitiveId);

            var checker = new ExcelConfigIntegrityChecker(fixture.Excel);
            ConfigIntegrityCheckOutcome check = checker.Check();
            ShapeOwnershipAssessment assessment = Classify(check, Scene(PrimitiveId));

            OwnedShapeDuplicateFinding duplicate = Assert.Single(assessment.Duplicates);
            Assert.Equal(copyName, duplicate.ShapeName);
            Assert.Equal(PrimitiveId, duplicate.SurvivorName);
            Assert.Equal(expectedTag, duplicate.ExpectedTag);
            Assert.DoesNotContain(
                check.Findings,
                finding => finding.Kind == ConfigIntegrityFindingKind.OwnedShapeDuplicate);

            // The full-outcome rule: this plan has no Refuse finding.
            ConfigIntegrityPlan rawPlan = ConfigIntegrityPlan.Build(check.Findings);
            Assert.DoesNotContain(
                rawPlan.RefusedFindings,
                finding => finding.Kind == ConfigIntegrityFindingKind.OwnedShapeWithoutValidTag
                    && string.Equals(finding.ShapeName, copyName, StringComparison.Ordinal));

            ShapeWriteOutcome deleted = writer.DeleteDuplicateOwnedShape(copyName, PrimitiveId, expectedTag);
            Assert.True(deleted.Succeeded, $"Duplicate delete refused: {deleted.Refusal}");

            // The survivor is untouched and every visible cell is byte-for-byte the healthy capture.
            Assert.Equal(expectedTag, survivor.AlternativeText);
            Assert.Contains(PrimitiveId, writer.ListOwned());
            WorksheetSnapshot repaired = WorksheetSnapshotReader.Capture(workbook, scope);
            WorksheetSnapshotReader.AssertEqual(healthy, repaired);

            // The second run has nothing to prove and deletes nothing.
            ConfigIntegrityCheckOutcome secondCheck = checker.Check();
            ShapeOwnershipAssessment second = Classify(secondCheck, Scene(PrimitiveId));
            Assert.Empty(second.Duplicates);
            Assert.Empty(second.UnexplainedDamagedNames);
            Assert.DoesNotContain(
                secondCheck.Findings,
                finding => finding.Kind == ConfigIntegrityFindingKind.OwnedShapeWithoutValidTag);

            survivor.Delete();
        }
        finally
        {
            await fixture.DisposeAsync().ConfigureAwait(true);
        }
    }

    [Trait("Category", "OfficeIntegration")]
    [Fact]
    public async Task A_stripped_tag_is_reported_and_left_on_the_sheet()
    {
        var fixture = new OfficeFixture();
        fixture.SuppressLeakSignal = true;
        try
        {
            await fixture.InitializeAsync().ConfigureAwait(true);
            Assert.True(fixture.RegisterXll(XllPath), $"Application.RegisterXLL returned false for '{XllPath}'.");

            using var scope = new OfficeFixture.ComScope();
            Excel.Workbook workbook = scope.Track(fixture.CreateWorkbook());
            WorkbookInitialiseOutcome initialised = new ExcelWorkbookInitialiser(fixture.Excel).Initialise();
            Assert.True(initialised.Succeeded, $"Initialise refused: {initialised.Refusal}");
            OfficeFixture.DisableChartProtection(workbook);

            Excel.Worksheet sheet = scope.Track((Excel.Worksheet)workbook.Sheets[GanttWorkbookContract.GanttSheetLabel]);
            var writer = new ExcelShapeWriter(fixture.Excel);
            Excel.Shape shape = scope.Track(CreateOwnedShape(writer, sheet, PrimitiveId));

            // The damage: strip the ownership tag. The name still looks like ours.
            shape.AlternativeText = string.Empty;

            ConfigIntegrityCheckOutcome check = new ExcelConfigIntegrityChecker(fixture.Excel).Check();
            ConfigIntegrityFinding finding = Assert.Single(
                check.Findings,
                candidate => candidate.Kind == ConfigIntegrityFindingKind.OwnedShapeWithoutValidTag);
            Assert.Equal(PrimitiveId, finding.ShapeName);
            Assert.Equal(ConfigRepairClassification.Refuse, ConfigIntegrityPlan.Classify(finding));

            ShapeOwnershipAssessment assessment = Classify(check, Scene(PrimitiveId));
            Assert.Empty(assessment.Duplicates);

            // Zero mutations: the shape survives its own report.
            Assert.Empty(writer.ListOwned());
            Excel.Shape stillThere = sheet.Shapes.Item(PrimitiveId);
            Assert.Equal(string.Empty, stillThere.AlternativeText);
            stillThere.Delete();
        }
        finally
        {
            await fixture.DisposeAsync().ConfigureAwait(true);
        }
    }

    [Trait("Category", "OfficeIntegration")]
    [Fact]
    public async Task A_user_sentinel_named_like_a_chart_shape_is_never_deleted()
    {
        var fixture = new OfficeFixture();
        fixture.SuppressLeakSignal = true;
        try
        {
            await fixture.InitializeAsync().ConfigureAwait(true);
            Assert.True(fixture.RegisterXll(XllPath), $"Application.RegisterXLL returned false for '{XllPath}'.");

            using var scope = new OfficeFixture.ComScope();
            Excel.Workbook workbook = scope.Track(fixture.CreateWorkbook());
            WorkbookInitialiseOutcome initialised = new ExcelWorkbookInitialiser(fixture.Excel).Initialise();
            Assert.True(initialised.Succeeded, $"Initialise refused: {initialised.Refusal}");
            OfficeFixture.DisableChartProtection(workbook);

            Excel.Worksheet sheet = scope.Track((Excel.Worksheet)workbook.Sheets[GanttWorkbookContract.GanttSheetLabel]);
            Excel.Shape sentinel = scope.Track(
                sheet.Shapes.AddShape(
                    Microsoft.Office.Core.MsoAutoShapeType.msoShapeRectangle,
                    200,
                    200,
                    50,
                    20));
            sentinel.Name = PrimitiveId;
            sentinel.AlternativeText = "Draft outline";

            ConfigIntegrityCheckOutcome check = new ExcelConfigIntegrityChecker(fixture.Excel).Check();
            Assert.DoesNotContain(
                check.ShapeObservations,
                observation => string.Equals(observation.Name, PrimitiveId, StringComparison.Ordinal));
            Assert.DoesNotContain(
                check.Findings,
                finding => finding.Kind == ConfigIntegrityFindingKind.OwnedShapeWithoutValidTag);

            ShapeOwnershipAssessment assessment = Classify(check, Scene());
            Assert.Empty(assessment.Duplicates);
            Assert.DoesNotContain(PrimitiveId, assessment.UnexplainedDamagedNames);

            Excel.Shape stillThere = sheet.Shapes.Item(PrimitiveId);
            Assert.Equal("Draft outline", stillThere.AlternativeText);
            stillThere.Delete();
        }
        finally
        {
            await fixture.DisposeAsync().ConfigureAwait(true);
        }
    }

    [Trait("Category", "OfficeIntegration")]
    [Fact]
    public async Task A_correctly_tagged_orphan_is_never_deleted_by_the_repair_path()
    {
        var fixture = new OfficeFixture();
        fixture.SuppressLeakSignal = true;
        try
        {
            await fixture.InitializeAsync().ConfigureAwait(true);
            Assert.True(fixture.RegisterXll(XllPath), $"Application.RegisterXLL returned false for '{XllPath}'.");

            using var scope = new OfficeFixture.ComScope();
            Excel.Workbook workbook = scope.Track(fixture.CreateWorkbook());
            WorkbookInitialiseOutcome initialised = new ExcelWorkbookInitialiser(fixture.Excel).Initialise();
            Assert.True(initialised.Succeeded, $"Initialise refused: {initialised.Refusal}");
            OfficeFixture.DisableChartProtection(workbook);

            Excel.Worksheet sheet = scope.Track((Excel.Worksheet)workbook.Sheets[GanttWorkbookContract.GanttSheetLabel]);
            var writer = new ExcelShapeWriter(fixture.Excel);
            Excel.Shape orphan = scope.Track(CreateOwnedShape(writer, sheet, PrimitiveId));

            // The last accepted scene does not reference this primitive: it is an orphan, which
            // only the refresh reconciliation may delete. R9.4 emits no orphan finding and the
            // repair path makes no delete call.
            ConfigIntegrityCheckOutcome check = new ExcelConfigIntegrityChecker(fixture.Excel).Check();
            ShapeOwnershipAssessment assessment = Classify(check, Scene("other:thing"));

            Assert.Empty(assessment.Duplicates);
            Assert.DoesNotContain(
                check.Findings,
                finding => finding.Kind == ConfigIntegrityFindingKind.OwnedShapeWithoutValidTag);

            Excel.Shape stillThere = sheet.Shapes.Item(PrimitiveId);
            Assert.Equal(ShapeOwnershipTag.ForPrimitiveId(PrimitiveId), stillThere.AlternativeText);
            stillThere.Delete();
        }
        finally
        {
            await fixture.DisposeAsync().ConfigureAwait(true);
        }
    }
}
