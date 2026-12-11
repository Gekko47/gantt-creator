using Excel = Microsoft.Office.Interop.Excel;
using GanttCreator.Core;
using GanttCreator.Core.ConfigIntegrity;
using GanttCreator.Office;
using Moq;

namespace GanttCreator.Office.ContractTests;

/// <summary>
/// R9.4 Option C at the checker boundary: one shape scan must produce both the report-only
/// damage findings and the observations the strict duplicate classifier consumes, and the
/// scanner must never expose user content as either.
/// </summary>
public sealed class ShapeOwnershipRepairTests
{
    private sealed class TestableChecker(
        Excel.Application application,
        IReadOnlyList<Excel._Worksheet?> sheets)
        : ExcelConfigIntegrityChecker(
            application,
            CatalogueReader(),
            TableReader(),
            chartLocator: ChartLocator())
    {
        internal override Excel.Worksheet GetSheetAt(Excel.Sheets collection, int index) =>
            (Excel.Worksheet)sheets[index - 1]!;

        private static IConfigCatalogueReader CatalogueReader()
        {
            var reader = new Mock<IConfigCatalogueReader>();
            _ = reader.Setup(r => r.Read())
                .Returns(ConfigReadOutcome.Refused(ConfigReadRefusalReason.TableMissing));
            return reader.Object;
        }

        private static IGanttTableReader TableReader()
        {
            var reader = new Mock<IGanttTableReader>();
            _ = reader.Setup(r => r.Read(It.IsAny<GanttChartRef?>()))
                .Returns(GanttTableReadOutcome.Refused(GanttTableReadRefusalReason.TableMissing));
            return reader.Object;
        }

        private static IGanttChartLocator ChartLocator()
        {
            var locator = new Mock<IGanttChartLocator>();
            _ = locator.Setup(l => l.FindAmbiguousCopies()).Returns([]);
            return locator.Object;
        }
    }

    private const string GanttSheetName = GanttWorkbookContract.GanttSheetLabel;

    private static Mock<Excel.Names> EmptyNames()
    {
        var names = new Mock<Excel.Names>();
        _ = names.SetupGet(n => n.Count).Returns(0);
        return names;
    }

    private static Mock<Excel.ListObjects> EmptyTables()
    {
        var tables = new Mock<Excel.ListObjects>();
        _ = tables.SetupGet(t => t.Count).Returns(0);
        return tables;
    }

    private static Excel.Worksheet ConfigSheet()
    {
        var sheet = new Mock<Excel.Worksheet>();
        _ = sheet.SetupGet(s => s.Name).Returns(GanttWorkbookContract.ConfigSheetName);
        _ = sheet.SetupGet(s => s.Visible).Returns(Excel.XlSheetVisibility.xlSheetVeryHidden);
        _ = sheet.SetupGet(s => s.ListObjects).Returns(EmptyTables().Object);
        _ = sheet.SetupGet(s => s.Names).Returns(EmptyNames().Object);
        return sheet.Object;
    }

    private static Excel.Range RangeAt(int row, int column)
    {
        var range = new Mock<Excel.Range>();
        _ = range.SetupGet(r => r.Row).Returns(row);
        _ = range.SetupGet(r => r.Column).Returns(column);
        return range.Object;
    }

    private static Excel.ListColumns Columns(params string[] names)
    {
        var columns = new Mock<Excel.ListColumns>();
        _ = columns.SetupGet(c => c.Count).Returns(names.Length);
        for (int index = 1; index <= names.Length; index++)
        {
            int captured = index;
            var column = new Mock<Excel.ListColumn>();
            _ = column.SetupGet(c => c.Name).Returns(names[captured - 1]);
            _ = columns.Setup(c => c[captured]).Returns(column.Object);
        }

        return columns.Object;
    }

    private static Excel.Shape Shape(string name, string alternativeText)
    {
        var shape = new Mock<Excel.Shape>();
        _ = shape.SetupGet(s => s.Name).Returns(name);
        _ = shape.SetupGet(s => s.AlternativeText).Returns(alternativeText);
        return shape.Object;
    }

    private static Excel.Shapes Shapes(params (string Name, string AlternativeText)[] entries)
    {
        var shapes = new Mock<Excel.Shapes>();
        _ = shapes.SetupGet(s => s.Count).Returns(entries.Length);
        for (int index = 1; index <= entries.Length; index++)
        {
            int captured = index;
            _ = shapes.Setup(s => s.Item(captured))
                .Returns(Shape(entries[captured - 1].Name, entries[captured - 1].AlternativeText));
        }

        return shapes.Object;
    }

    private static Excel.Worksheet GanttSheet(Excel.Shapes shapes)
    {
        var table = new Mock<Excel.ListObject>();
        _ = table.SetupGet(t => t.Name).Returns(GanttTableSchema.TableName);
        _ = table.SetupGet(t => t.ListColumns)
            .Returns(Columns([.. GanttTableSchema.Default.Columns.Select(column => column.Name)]));
        _ = table.SetupGet(t => t.Range)
            .Returns(RangeAt(GanttSheetLayout.HeaderRowIndex, GanttSheetLayout.TableOriginColumnIndex));

        var tables = new Mock<Excel.ListObjects>();
        _ = tables.SetupGet(t => t.Count).Returns(1);
        _ = tables.Setup(t => t[It.IsAny<int>()]).Returns(table.Object);

        var sheet = new Mock<Excel.Worksheet>();
        _ = sheet.SetupGet(s => s.Name).Returns(GanttSheetName);
        _ = sheet.SetupGet(s => s.ListObjects).Returns(tables.Object);
        _ = sheet.SetupGet(s => s.Names).Returns(EmptyNames().Object);
        _ = sheet.SetupGet(s => s.Shapes).Returns(shapes);
        _ = sheet.SetupGet(s => s.Visible).Returns(Excel.XlSheetVisibility.xlSheetVisible);
        return sheet.Object;
    }

    private static ConfigIntegrityCheckOutcome Check(Excel.Shapes shapes)
    {
        IReadOnlyList<Excel._Worksheet?> sheets = [ConfigSheet(), GanttSheet(shapes)];

        var collection = new Mock<Excel.Sheets>();
        _ = collection.SetupGet(s => s.Count).Returns(sheets.Count);

        var workbook = new Mock<Excel.Workbook>();
        _ = workbook.SetupGet(w => w.Sheets).Returns(collection.Object);
        _ = workbook.SetupGet(w => w.Names).Returns(EmptyNames().Object);

        var application = new Mock<Excel.Application>();
        _ = application.SetupGet(a => a.ActiveWorkbook).Returns(workbook.Object);

        return new TestableChecker(application.Object, sheets).Check();
    }

    private static HashSet<string> Scene(params string[] ids) => new(ids, StringComparer.Ordinal);

    private static ShapeOwnershipAssessment Classify(
        ConfigIntegrityCheckOutcome check,
        IReadOnlySet<string>? expectedIds) =>
        ShapeOwnershipClassifier.Classify(
            check.ShapeObservations,
            ShapeOwnershipTag.Prefix,
            ShapeOwnershipTag.ForPrimitiveId,
            GanttChartContract.CouldBeOwnedPrimitiveName,
            expectedIds);

    [Fact]
    public void Check_outcome_carries_observations_in_collection_order()
    {
        const string Survivor = "1:Bar";
        const string Damaged = "1:Label";
        ConfigIntegrityCheckOutcome check = Check(
            Shapes(
                (Survivor, ShapeOwnershipTag.ForPrimitiveId(Survivor)),
                (Damaged, string.Empty),
                ("Plan: Q3", "Draft outline")));

        Assert.Equal(
            [Survivor, Damaged],
            check.ShapeObservations.Select(observation => observation.Name));
        Assert.Equal([1, 2], check.ShapeObservations.Select(observation => observation.CollectionIndex));
    }

    [Fact]
    public void An_owned_shape_finding_carries_its_shape_name()
    {
        const string Damaged = "1:Label";
        ConfigIntegrityCheckOutcome check = Check(Shapes((Damaged, string.Empty)));

        ConfigIntegrityFinding finding = Assert.Single(
            check.Findings,
            candidate => candidate.Kind == ConfigIntegrityFindingKind.OwnedShapeWithoutValidTag);

        Assert.Equal(Damaged, finding.ShapeName);
        Assert.Equal(ConfigRepairClassification.Refuse, ConfigIntegrityPlan.Classify(finding));
    }

    [Fact]
    public void A_proven_duplicate_is_detected_by_the_checker_and_classifier()
    {
        const string Survivor = "1:Bar";
        const string Duplicate = "1:Bar (2)";
        ConfigIntegrityCheckOutcome check = Check(
            Shapes(
                (Survivor, ShapeOwnershipTag.ForPrimitiveId(Survivor)),
                (Duplicate, ShapeOwnershipTag.ForPrimitiveId(Survivor))));

        ShapeOwnershipAssessment assessment = Classify(check, Scene(Survivor));

        OwnedShapeDuplicateFinding duplicate = Assert.Single(assessment.Duplicates);
        Assert.Equal(Duplicate, duplicate.ShapeName);
        Assert.Equal(Survivor, duplicate.SurvivorName);
        Assert.Equal(2, duplicate.CollectionIndex);
        Assert.Equal(1, duplicate.SurvivorCollectionIndex);
    }

    [Fact]
    public void A_missing_tag_produces_zero_duplicates_and_stays_refused()
    {
        const string Damaged = "1:Bar (2)";
        ConfigIntegrityCheckOutcome check = Check(Shapes((Damaged, string.Empty)));

        ShapeOwnershipAssessment assessment = Classify(check, Scene());

        Assert.Empty(assessment.Duplicates);
        Assert.Contains(Damaged, assessment.UnexplainedDamagedNames);
        ConfigIntegrityFinding finding = Assert.Single(
            check.Findings,
            candidate => candidate.Kind == ConfigIntegrityFindingKind.OwnedShapeWithoutValidTag);
        Assert.Equal(ConfigRepairClassification.Refuse, ConfigIntegrityPlan.Classify(finding));
    }

    [Fact]
    public void A_user_sentinel_is_never_an_observation_or_a_finding()
    {
        ConfigIntegrityCheckOutcome check = Check(Shapes(("Plan: Q3", "Draft outline")));

        Assert.Empty(check.ShapeObservations);
        Assert.DoesNotContain(
            check.Findings,
            finding => finding.Kind == ConfigIntegrityFindingKind.OwnedShapeWithoutValidTag);
    }

    [Fact]
    public void A_prefix_tagged_shape_outside_the_namespace_is_observed_but_ignored()
    {
        ConfigIntegrityCheckOutcome check = Check(
            Shapes(("Plan Q3", ShapeOwnershipTag.ForPrimitiveId("something-else"))));

        ShapeOwnershipObservation observation = Assert.Single(check.ShapeObservations);
        Assert.Equal("Plan Q3", observation.Name);

        ShapeOwnershipAssessment assessment = Classify(check, Scene());
        Assert.Empty(assessment.Duplicates);
        Assert.Empty(assessment.UnexplainedDamagedNames);
    }

    [Fact]
    public void A_shape_with_the_survivor_tag_is_a_duplicate_regardless_of_its_name()
    {
        // Positional identity: the host preserved the custom name on the copy, and even an
        // arbitrary rename cannot make a shape carrying the scene entity's tag stop being a
        // duplicate of it. The lower index survives.
        const string Survivor = "1:Bar";
        const string Renamed = "1:Bar (copy)";
        ConfigIntegrityCheckOutcome check = Check(
            Shapes(
                (Survivor, ShapeOwnershipTag.ForPrimitiveId(Survivor)),
                (Renamed, ShapeOwnershipTag.ForPrimitiveId(Survivor))));

        ShapeOwnershipAssessment assessment = Classify(check, Scene(Survivor));

        OwnedShapeDuplicateFinding duplicate = Assert.Single(assessment.Duplicates);
        Assert.Equal(Renamed, duplicate.ShapeName);
        Assert.Equal(2, duplicate.CollectionIndex);
        Assert.Equal(1, duplicate.SurvivorCollectionIndex);
        Assert.Empty(assessment.UnexplainedDamagedNames);
    }
}
