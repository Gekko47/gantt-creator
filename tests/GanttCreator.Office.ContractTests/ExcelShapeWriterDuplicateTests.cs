using Excel = Microsoft.Office.Interop.Excel;
using GanttCreator.Office;
using Moq;

namespace GanttCreator.Office.ContractTests;

/// <summary>
/// R9.4 Option C: the narrowly scoped duplicate delete. The adapter must prove the caller's
/// survivor link and the live shape's tag before it deletes exactly one shape, and it must
/// refuse without a delete call on every other path.
/// </summary>
public sealed class ExcelShapeWriterDuplicateTests
{
    private sealed class DuplicateWriter(
        object? application,
        IWorksheetProtectionGuard guard,
        Excel.Shape? existing,
        ShapeOwnershipScheme? scheme = null)
        : ExcelShapeWriter(application, guard, ownershipScheme: scheme)
    {
        internal override Excel._Worksheet? FindGanttWorksheet(Excel.Sheets sheets) =>
            new Mock<Excel._Worksheet>().Object;

        internal override Excel.Shapes? GetShapes(Excel._Worksheet sheet) =>
            new Mock<Excel.Shapes>().Object;

        internal override Excel.Shape? FindShapeByName(Excel.Shapes shapes, string name) => existing;

        internal override int GetShapeCount(Excel.Shapes shapes) => existing is null ? 0 : 1;

        internal override Excel.Shape? GetShapeAt(Excel.Shapes shapes, int index) =>
            index == 1 ? existing : null;
    }

    private static Mock<Excel.Application> ActiveApplication()
    {
        var workbook = new Mock<Excel.Workbook>();
        _ = workbook.Setup(w => w.Sheets).Returns(new Mock<Excel.Sheets>().Object);
        var application = new Mock<Excel.Application>();
        _ = application.Setup(a => a.ActiveWorkbook).Returns(workbook.Object);
        return application;
    }

    private static Mock<IWorksheetProtectionGuard> ClearGuard(
        ProtectionGuardOutcome target = ProtectionGuardOutcome.NotProtected)
    {
        var guard = new Mock<IWorksheetProtectionGuard>();
        _ = guard.Setup(g => g.Query()).Returns(ProtectionGuardOutcome.NotProtected);
        _ = guard.Setup(g => g.QueryTarget(It.IsAny<object>())).Returns(target);
        return guard;
    }

    private static (Mock<Excel.Shape> Shape, Func<int> DeleteCount) ShapeCarrying(string alternativeText)
    {
        int deletes = 0;
        var shape = new Mock<Excel.Shape>();
        _ = shape.SetupGet(s => s.AlternativeText).Returns(alternativeText);
        _ = shape.Setup(s => s.Delete()).Callback(() => deletes++);
        return (shape, () => deletes);
    }

    [Fact]
    public void A_matching_tag_deletes_exactly_once()
    {
        const string Survivor = "1:Bar";
        const string Duplicate = "1:Bar (2)";
        string tag = ShapeOwnershipTag.ForPrimitiveId(Survivor);
        (Mock<Excel.Shape> shape, Func<int> deleteCount) = ShapeCarrying(tag);
        var writer = new DuplicateWriter(ActiveApplication().Object, ClearGuard().Object, shape.Object);

        ShapeWriteOutcome outcome = writer.DeleteDuplicateOwnedShape(Duplicate, Survivor, tag);

        Assert.True(outcome.Succeeded);
        Assert.Equal(1, deleteCount());
    }

    [Fact]
    public void The_exact_survivor_tag_is_required_before_delete()
    {
        const string Survivor = "1:Bar";
        string expectedTag = ShapeOwnershipTag.ForPrimitiveId(Survivor);

        // A well-formed tag for some OTHER identifier is not the survivor's tag: a format check
        // alone would delete the wrong shape.
        (Mock<Excel.Shape> shape, Func<int> deleteCount) =
            ShapeCarrying(ShapeOwnershipTag.ForPrimitiveId("1:Other"));
        var writer = new DuplicateWriter(ActiveApplication().Object, ClearGuard().Object, shape.Object);

        ShapeWriteOutcome outcome = writer.DeleteDuplicateOwnedShape("1:Bar (2)", Survivor, expectedTag);

        Assert.Equal(ShapeWriteRefusal.NotFound, outcome.Refusal);
        Assert.Equal(0, deleteCount());
    }

    [Fact]
    public void A_wrong_tag_is_refused_as_not_found_and_delete_is_never_called()
    {
        const string Survivor = "1:Bar";
        string expectedTag = ShapeOwnershipTag.ForPrimitiveId(Survivor);
        (Mock<Excel.Shape> shape, Func<int> deleteCount) = ShapeCarrying("a note the user typed");
        var writer = new DuplicateWriter(ActiveApplication().Object, ClearGuard().Object, shape.Object);

        ShapeWriteOutcome outcome = writer.DeleteDuplicateOwnedShape("1:Bar (2)", Survivor, expectedTag);

        Assert.Equal(ShapeWriteRefusal.NotFound, outcome.Refusal);
        Assert.Equal(0, deleteCount());
    }

    [Fact]
    public void A_missing_shape_is_refused_as_not_found()
    {
        const string Survivor = "1:Bar";
        string tag = ShapeOwnershipTag.ForPrimitiveId(Survivor);
        var writer = new DuplicateWriter(ActiveApplication().Object, ClearGuard().Object, existing: null);

        ShapeWriteOutcome outcome = writer.DeleteDuplicateOwnedShape("1:Bar (2)", Survivor, tag);

        Assert.Equal(ShapeWriteRefusal.NotFound, outcome.Refusal);
    }

    [Fact]
    public void A_caller_tag_that_is_not_the_survivors_tag_is_refused_before_the_host_lookup()
    {
        const string Survivor = "1:Bar";
        (Mock<Excel.Shape> shape, Func<int> deleteCount) = ShapeCarrying(ShapeOwnershipTag.ForPrimitiveId(Survivor));
        var writer = new DuplicateWriter(ActiveApplication().Object, ClearGuard().Object, shape.Object);

        ShapeWriteOutcome outcome = writer.DeleteDuplicateOwnedShape(
            "1:Bar (2)",
            Survivor,
            ShapeOwnershipTag.ForPrimitiveId("1:Other"));

        Assert.Equal(ShapeWriteRefusal.NotFound, outcome.Refusal);
        Assert.Equal(0, deleteCount());
    }

    [Fact]
    public void A_staging_writer_refuses_the_duplicate_delete()
    {
        const string Survivor = "1:Bar";
        (Mock<Excel.Shape> shape, Func<int> deleteCount) = ShapeCarrying(ShapeOwnershipTag.ForPrimitiveId(Survivor));
        var writer = new DuplicateWriter(
            ActiveApplication().Object,
            ClearGuard().Object,
            shape.Object,
            ShapeOwnershipScheme.Staging);

        ShapeWriteOutcome outcome = writer.DeleteDuplicateOwnedShape(
            "1:Bar (2)",
            Survivor,
            ShapeOwnershipTag.ForPrimitiveId(Survivor));

        Assert.Equal(ShapeWriteRefusal.NotFound, outcome.Refusal);
        Assert.Equal(0, deleteCount());
    }

    [Fact]
    public void A_protected_target_refuses_before_any_delete()
    {
        const string Survivor = "1:Bar";
        string tag = ShapeOwnershipTag.ForPrimitiveId(Survivor);
        (Mock<Excel.Shape> shape, Func<int> deleteCount) = ShapeCarrying(tag);
        var writer = new DuplicateWriter(
            ActiveApplication().Object,
            ClearGuard(ProtectionGuardOutcome.SheetProtected).Object,
            shape.Object);

        ShapeWriteOutcome outcome = writer.DeleteDuplicateOwnedShape("1:Bar (2)", Survivor, tag);

        Assert.Equal(ShapeWriteRefusal.TargetProtected, outcome.Refusal);
        Assert.Equal(0, deleteCount());
    }

    [Theory]
    [InlineData(null, "1:Bar", "tag")]
    [InlineData("1:Bar (2)", null, "tag")]
    [InlineData("1:Bar (2)", "1:Bar", null)]
    [InlineData("   ", "1:Bar", "tag")]
    public void The_duplicate_delete_rejects_a_blank_argument(
        string? shapeName,
        string? survivorName,
        string? expectedTag)
    {
        var writer = new DuplicateWriter(ActiveApplication().Object, ClearGuard().Object, existing: null);

        _ = Assert.ThrowsAny<ArgumentException>(() =>
            writer.DeleteDuplicateOwnedShape(shapeName!, survivorName!, expectedTag!));
    }
}
