using Excel = Microsoft.Office.Interop.Excel;
using GanttCreator.Office;
using Moq;

namespace GanttCreator.Office.ContractTests;

/// <summary>
/// R9.4 Option C, positional identity: the narrowly scoped duplicate delete must resolve both
/// shapes by host collection index, prove the caller's survivor link, the index order, and both
/// live tag reads, and it must refuse without a delete call on every other path. The live host
/// preserves a custom name through copy/paste, so a name lookup would find the survivor.
/// </summary>
public sealed class ExcelShapeWriterDuplicateTests
{
    private sealed class DuplicateWriter(
        object? application,
        IWorksheetProtectionGuard guard,
        IReadOnlyDictionary<int, Excel.Shape?> shapesByIndex,
        int shapeCount,
        ShapeOwnershipScheme? scheme = null)
        : ExcelShapeWriter(application, guard, ownershipScheme: scheme)
    {
        internal override Excel._Worksheet? FindGanttWorksheet(Excel.Sheets sheets) =>
            new Mock<Excel._Worksheet>().Object;

        internal override Excel.Shapes? GetShapes(Excel._Worksheet sheet) =>
            new Mock<Excel.Shapes>().Object;

        internal override int GetShapeCount(Excel.Shapes shapes) => shapeCount;

        internal override Excel.Shape? GetShapeAt(Excel.Shapes shapes, int index) =>
            shapesByIndex.TryGetValue(index, out Excel.Shape? shape) ? shape : null;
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

    private static (Mock<Excel.Shape> Shape, Func<int> DeleteCount) ShapeCarrying(
        string alternativeText,
        string name = "1:Bar")
    {
        int deletes = 0;
        var shape = new Mock<Excel.Shape>();
        _ = shape.SetupGet(s => s.Name).Returns(name);
        _ = shape.SetupGet(s => s.AlternativeText).Returns(alternativeText);
        _ = shape.Setup(s => s.Delete()).Callback(() => deletes++);
        return (shape, () => deletes);
    }

    /// <summary>One survivor at index 1 and one duplicate at index 2 carrying the same tag.</summary>
    private static DuplicateWriter MatchingPair(
        string survivorName,
        string expectedTag,
        out Func<int> survivorDeletes,
        out Func<int> duplicateDeletes)
    {
        (Mock<Excel.Shape> survivor, Func<int> survivorDeleteCount) =
            ShapeCarrying(expectedTag, survivorName);
        (Mock<Excel.Shape> duplicate, Func<int> duplicateDeleteCount) =
            ShapeCarrying(expectedTag, survivorName);
        survivorDeletes = survivorDeleteCount;
        duplicateDeletes = duplicateDeleteCount;

        return new DuplicateWriter(
            ActiveApplication().Object,
            ClearGuard().Object,
            new Dictionary<int, Excel.Shape?> { [1] = survivor.Object, [2] = duplicate.Object },
            shapeCount: 2);
    }

    [Fact]
    public void A_matching_tag_deletes_the_higher_index_shape_and_leaves_the_lower_one()
    {
        const string Survivor = "1:Bar";
        string tag = ShapeOwnershipTag.ForPrimitiveId(Survivor);
        DuplicateWriter writer = MatchingPair(
            Survivor,
            tag,
            out Func<int> survivorDeletes,
            out Func<int> duplicateDeletes);

        ShapeWriteOutcome outcome = writer.DeleteDuplicateOwnedShape(2, 1, Survivor, tag);

        Assert.True(outcome.Succeeded);
        Assert.Equal(0, survivorDeletes());
        Assert.Equal(1, duplicateDeletes());
    }

    [Fact]
    public void An_index_at_or_below_the_survivor_is_refused_before_any_delete()
    {
        const string Survivor = "1:Bar";
        string tag = ShapeOwnershipTag.ForPrimitiveId(Survivor);
        DuplicateWriter writer = MatchingPair(
            Survivor,
            tag,
            out Func<int> survivorDeletes,
            out Func<int> duplicateDeletes);

        ShapeWriteOutcome sameIndex = writer.DeleteDuplicateOwnedShape(1, 1, Survivor, tag);
        ShapeWriteOutcome lowerIndex = writer.DeleteDuplicateOwnedShape(1, 2, Survivor, tag);

        Assert.Equal(ShapeWriteRefusal.NotFound, sameIndex.Refusal);
        Assert.Equal(ShapeWriteRefusal.NotFound, lowerIndex.Refusal);
        Assert.Equal(0, survivorDeletes());
        Assert.Equal(0, duplicateDeletes());
    }

    [Fact]
    public void The_exact_survivor_tag_is_required_before_delete()
    {
        const string Survivor = "1:Bar";
        string expectedTag = ShapeOwnershipTag.ForPrimitiveId(Survivor);

        // A well-formed tag for some OTHER identifier is not the survivor's tag: a format check
        // alone would delete the wrong shape.
        (Mock<Excel.Shape> survivor, Func<int> survivorDeletes) =
            ShapeCarrying(ShapeOwnershipTag.ForPrimitiveId("1:Other"));
        (Mock<Excel.Shape> duplicate, Func<int> duplicateDeletes) = ShapeCarrying(expectedTag);
        var writer = new DuplicateWriter(
            ActiveApplication().Object,
            ClearGuard().Object,
            new Dictionary<int, Excel.Shape?> { [1] = survivor.Object, [2] = duplicate.Object },
            shapeCount: 2);

        ShapeWriteOutcome outcome = writer.DeleteDuplicateOwnedShape(2, 1, Survivor, expectedTag);

        Assert.Equal(ShapeWriteRefusal.NotFound, outcome.Refusal);
        Assert.Equal(0, survivorDeletes());
        Assert.Equal(0, duplicateDeletes());
    }

    [Fact]
    public void A_duplicate_wrong_tag_is_refused_as_not_found_and_delete_is_never_called()
    {
        const string Survivor = "1:Bar";
        string expectedTag = ShapeOwnershipTag.ForPrimitiveId(Survivor);
        (Mock<Excel.Shape> survivor, Func<int> survivorDeletes) = ShapeCarrying(expectedTag);
        (Mock<Excel.Shape> duplicate, Func<int> duplicateDeletes) =
            ShapeCarrying("a note the user typed");
        var writer = new DuplicateWriter(
            ActiveApplication().Object,
            ClearGuard().Object,
            new Dictionary<int, Excel.Shape?> { [1] = survivor.Object, [2] = duplicate.Object },
            shapeCount: 2);

        ShapeWriteOutcome outcome = writer.DeleteDuplicateOwnedShape(2, 1, Survivor, expectedTag);

        Assert.Equal(ShapeWriteRefusal.NotFound, outcome.Refusal);
        Assert.Equal(0, survivorDeletes());
        Assert.Equal(0, duplicateDeletes());
    }

    [Fact]
    public void A_survivor_that_no_longer_carries_the_tag_refuses_the_delete()
    {
        const string Survivor = "1:Bar";
        string expectedTag = ShapeOwnershipTag.ForPrimitiveId(Survivor);

        // The survivor was re-tagged after the check: deleting the higher-index shape would
        // remove the only live shape carrying the scene entity's tag.
        (Mock<Excel.Shape> survivor, Func<int> survivorDeletes) = ShapeCarrying(string.Empty);
        (Mock<Excel.Shape> duplicate, Func<int> duplicateDeletes) = ShapeCarrying(expectedTag);
        var writer = new DuplicateWriter(
            ActiveApplication().Object,
            ClearGuard().Object,
            new Dictionary<int, Excel.Shape?> { [1] = survivor.Object, [2] = duplicate.Object },
            shapeCount: 2);

        ShapeWriteOutcome outcome = writer.DeleteDuplicateOwnedShape(2, 1, Survivor, expectedTag);

        Assert.Equal(ShapeWriteRefusal.NotFound, outcome.Refusal);
        Assert.Equal(0, survivorDeletes());
        Assert.Equal(0, duplicateDeletes());
    }

    [Fact]
    public void A_missing_shape_is_refused_as_not_found()
    {
        const string Survivor = "1:Bar";
        string tag = ShapeOwnershipTag.ForPrimitiveId(Survivor);
        var writer = new DuplicateWriter(
            ActiveApplication().Object,
            ClearGuard().Object,
            new Dictionary<int, Excel.Shape?>(),
            shapeCount: 0);

        ShapeWriteOutcome outcome = writer.DeleteDuplicateOwnedShape(2, 1, Survivor, tag);

        Assert.Equal(ShapeWriteRefusal.NotFound, outcome.Refusal);
    }

    [Fact]
    public void A_caller_tag_that_is_not_the_survivors_tag_is_refused_before_the_host_lookup()
    {
        const string Survivor = "1:Bar";
        (Mock<Excel.Shape> shape, _) = ShapeCarrying(ShapeOwnershipTag.ForPrimitiveId(Survivor));
        var writer = new DuplicateWriter(
            ActiveApplication().Object,
            ClearGuard().Object,
            new Dictionary<int, Excel.Shape?> { [1] = shape.Object, [2] = shape.Object },
            shapeCount: 2);

        ShapeWriteOutcome outcome = writer.DeleteDuplicateOwnedShape(
            2,
            1,
            Survivor,
            ShapeOwnershipTag.ForPrimitiveId("1:Other"));

        Assert.Equal(ShapeWriteRefusal.NotFound, outcome.Refusal);
    }

    [Fact]
    public void A_staging_writer_refuses_the_duplicate_delete()
    {
        const string Survivor = "1:Bar";
        string tag = ShapeOwnershipTag.ForPrimitiveId(Survivor);
        DuplicateWriter writer = new(
            ActiveApplication().Object,
            ClearGuard().Object,
            new Dictionary<int, Excel.Shape?> { [1] = ShapeCarrying(tag).Shape.Object },
            shapeCount: 1,
            ShapeOwnershipScheme.Staging);

        ShapeWriteOutcome outcome = writer.DeleteDuplicateOwnedShape(2, 1, Survivor, tag);

        Assert.Equal(ShapeWriteRefusal.NotFound, outcome.Refusal);
    }

    [Fact]
    public void A_protected_target_refuses_before_any_delete()
    {
        const string Survivor = "1:Bar";
        string tag = ShapeOwnershipTag.ForPrimitiveId(Survivor);
        DuplicateWriter matching = MatchingPair(
            Survivor,
            tag,
            out _,
            out Func<int> duplicateDeletes);
        var protectedWriter = new DuplicateWriter(
            ActiveApplication().Object,
            ClearGuard(ProtectionGuardOutcome.SheetProtected).Object,
            new Dictionary<int, Excel.Shape?>
            {
                [1] = ShapeCarrying(tag).Shape.Object,
                [2] = ShapeCarrying(tag).Shape.Object,
            },
            shapeCount: 2);

        ShapeWriteOutcome outcome = protectedWriter.DeleteDuplicateOwnedShape(2, 1, Survivor, tag);

        Assert.Equal(ShapeWriteRefusal.TargetProtected, outcome.Refusal);
        Assert.Equal(0, duplicateDeletes());
        _ = matching;
    }

    [Theory]
    [InlineData(0, 1, "1:Bar", "tag")]
    [InlineData(2, 0, "1:Bar", "tag")]
    [InlineData(2, 1, null, "tag")]
    [InlineData(2, 1, "1:Bar", null)]
    [InlineData(2, 1, "   ", "tag")]
    public void The_duplicate_delete_rejects_a_blank_argument(
        int collectionIndex,
        int survivorCollectionIndex,
        string? survivorName,
        string? expectedTag)
    {
        var writer = new DuplicateWriter(
            ActiveApplication().Object,
            ClearGuard().Object,
            new Dictionary<int, Excel.Shape?>(),
            shapeCount: 0);

        _ = Assert.ThrowsAny<ArgumentException>(() =>
            writer.DeleteDuplicateOwnedShape(
                collectionIndex,
                survivorCollectionIndex,
                survivorName!,
                expectedTag!));
    }
}
