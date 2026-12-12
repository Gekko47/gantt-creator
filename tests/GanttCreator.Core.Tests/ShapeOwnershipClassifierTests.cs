using GanttCreator.Core.ConfigIntegrity;

namespace GanttCreator.Core.Tests;

/// <summary>
/// R9.4 Option C, positional identity: two or more shapes carrying the same contract tag are a
/// duplicate group when that tag belongs to exactly one scene primitive; the lowest host
/// collection index survives and every higher index is a duplicate. The name, including any
/// copy suffix the host may or may not produce, is never part of the proof.
/// </summary>
/// <remarks>
/// The classifier is pure Core and takes the tag factory and owned-name predicate from the
/// caller (ADR-0019 D5), so these tests use a local prefix and a colon-based name rule. That keeps
/// the <c>GanttCreator.</c> literal out of Core while exercising the exact algorithm the Office
/// checker and the AddIn command call.
/// </remarks>
public sealed class ShapeOwnershipClassifierTests
{
    private const string _prefix = "tag:";

    private static string TagFor(string primitiveId) => _prefix + primitiveId;

    private static bool IsOwnedName(string name) => name.Contains(':', StringComparison.Ordinal);

    private static ShapeOwnershipAssessment Classify(
        IReadOnlySet<string>? expectedIds,
        params ShapeOwnershipObservation[] observations) =>
        ShapeOwnershipClassifier.Classify(
            observations,
            _prefix,
            TagFor,
            IsOwnedName,
            expectedIds);

    private static ShapeOwnershipObservation Shape(
        string name,
        string? alternativeText,
        int collectionIndex) =>
        new(name, alternativeText, collectionIndex);

    private static HashSet<string> Scene(params string[] ids) =>
        new(ids, StringComparer.Ordinal);

    [Fact]
    public void A_copied_shape_whose_tag_matches_the_unique_owned_survivor_is_a_duplicate()
    {
        ShapeOwnershipAssessment assessment = Classify(
            Scene("1:Bar"),
            Shape("1:Bar", TagFor("1:Bar"), 1),
            Shape("1:Bar (2)", TagFor("1:Bar"), 2));

        OwnedShapeDuplicateFinding duplicate = Assert.Single(assessment.Duplicates);
        Assert.Equal("1:Bar (2)", duplicate.ShapeName);
        Assert.Equal("1:Bar", duplicate.SurvivorName);
        Assert.Equal(TagFor("1:Bar"), duplicate.ExpectedTag);
        Assert.Equal(2, duplicate.CollectionIndex);
        Assert.Equal(1, duplicate.SurvivorCollectionIndex);
        Assert.Empty(assessment.UnexplainedDamagedNames);
        Assert.Equal(0, assessment.DeferredDuplicateChecks);
    }

    [Fact]
    public void Two_shapes_with_the_same_tag_are_a_duplicate_even_when_the_host_preserved_the_name()
    {
        // Measured live on Excel 16.0 build 20625: a pasted copy keeps the original custom name,
        // so both observations can carry exactly the same name and tag. Only the position tells
        // them apart.
        ShapeOwnershipAssessment assessment = Classify(
            Scene("1:Bar"),
            Shape("1:Bar", TagFor("1:Bar"), 1),
            Shape("1:Bar", TagFor("1:Bar"), 2));

        OwnedShapeDuplicateFinding duplicate = Assert.Single(assessment.Duplicates);
        Assert.Equal("1:Bar", duplicate.ShapeName);
        Assert.Equal("1:Bar", duplicate.SurvivorName);
        Assert.Equal(2, duplicate.CollectionIndex);
        Assert.Equal(1, duplicate.SurvivorCollectionIndex);
    }

    [Fact]
    public void A_copy_name_suffix_is_irrelevant_to_the_duplicate_proof()
    {
        // No suffix, one suffix, or an arbitrary rename: the tag and the position decide.
        ShapeOwnershipAssessment assessment = Classify(
            Scene("1:Bar"),
            Shape("1:Bar", TagFor("1:Bar"), 1),
            Shape("1:Bar (copy)", TagFor("1:Bar"), 2));

        OwnedShapeDuplicateFinding duplicate = Assert.Single(assessment.Duplicates);
        Assert.Equal("1:Bar (copy)", duplicate.ShapeName);
        Assert.Equal(2, duplicate.CollectionIndex);
    }

    [Fact]
    public void A_single_shape_is_never_a_duplicate()
    {
        ShapeOwnershipAssessment assessment = Classify(
            Scene("1:Bar"),
            Shape("1:Bar", TagFor("1:Bar"), 1));

        Assert.Empty(assessment.Duplicates);
        Assert.Empty(assessment.UnexplainedDamagedNames);
        Assert.Equal(0, assessment.DeferredDuplicateChecks);
    }

    [Fact]
    public void Two_shapes_with_different_tags_are_not_duplicates()
    {
        ShapeOwnershipAssessment assessment = Classify(
            Scene("1:Bar", "1:Other"),
            Shape("1:Bar", TagFor("1:Bar"), 1),
            Shape("1:Bar (2)", TagFor("1:Other"), 2));

        Assert.Empty(assessment.Duplicates);
    }

    [Fact]
    public void A_candidate_tag_that_differs_from_the_survivor_tag_is_not_a_duplicate()
    {
        ShapeOwnershipAssessment assessment = Classify(
            Scene("1:Bar"),
            Shape("1:Bar", TagFor("1:Bar"), 1),
            Shape("1:Bar (2)", TagFor("1:Other"), 2));

        Assert.Empty(assessment.Duplicates);
        Assert.Equal(["1:Bar (2)"], assessment.UnexplainedDamagedNames);
    }

    [Fact]
    public void A_shape_whose_tag_is_absent_from_the_scene_is_not_a_duplicate()
    {
        // Two shapes share a tag, but no accepted scene primitive produces it: the tag cannot
        // account for an entity, so neither shape may be deleted.
        ShapeOwnershipAssessment assessment = Classify(
            Scene("1:Bar"),
            Shape("1:Baz", TagFor("1:Baz"), 1),
            Shape("1:Baz (2)", TagFor("1:Baz"), 2));

        Assert.Empty(assessment.Duplicates);
        Assert.Contains("1:Baz (2)", assessment.UnexplainedDamagedNames);
    }

    [Fact]
    public void An_exact_copy_whose_tag_is_absent_from_the_scene_is_deferred_not_silent()
    {
        // CR03: both shapes carry the same name and a tag matching that name, but the accepted
        // scene contains no such primitive. Neither proven nor unexplained; the group defers.
        ShapeOwnershipAssessment assessment = Classify(
            Scene("1:Other"),
            Shape("1:Baz", TagFor("1:Baz"), 1),
            Shape("1:Baz", TagFor("1:Baz"), 2));

        Assert.Empty(assessment.Duplicates);
        Assert.Empty(assessment.UnexplainedDamagedNames);
        Assert.Equal(1, assessment.DeferredDuplicateChecks);
    }

    [Fact]
    public void A_blank_tag_never_forms_a_duplicate_group()
    {
        ShapeOwnershipAssessment assessment = Classify(
            Scene("1:Bar"),
            Shape("1:Bar", string.Empty, 1),
            Shape("1:Bar (2)", TagFor("1:Bar"), 2));

        Assert.Empty(assessment.Duplicates);
        Assert.Contains("1:Bar (2)", assessment.UnexplainedDamagedNames);
    }

    [Fact]
    public void A_missing_survivor_leaves_the_candidate_unexplained()
    {
        ShapeOwnershipAssessment assessment = Classify(
            Scene(),
            Shape("1:Bar (2)", TagFor("1:Bar"), 1));

        Assert.Empty(assessment.Duplicates);
        Assert.Equal(["1:Bar (2)"], assessment.UnexplainedDamagedNames);
    }

    [Fact]
    public void Three_shapes_sharing_a_tag_yield_the_two_higher_indices_as_duplicates()
    {
        ShapeOwnershipAssessment assessment = Classify(
            Scene("1:Bar"),
            Shape("1:Bar", TagFor("1:Bar"), 1),
            Shape("1:Bar", TagFor("1:Bar"), 2),
            Shape("1:Bar", TagFor("1:Bar"), 3));

        Assert.Equal([2, 3], assessment.Duplicates.Select(duplicate => duplicate.CollectionIndex));
        Assert.All(assessment.Duplicates, duplicate =>
            Assert.Equal(1, duplicate.SurvivorCollectionIndex));
    }

    [Fact]
    public void Two_copies_of_one_survivor_yield_two_duplicates()
    {
        ShapeOwnershipAssessment assessment = Classify(
            Scene("1:Bar"),
            Shape("1:Bar", TagFor("1:Bar"), 1),
            Shape("1:Bar (2)", TagFor("1:Bar"), 2),
            Shape("1:Bar (3)", TagFor("1:Bar"), 3));

        Assert.Equal(
            ["1:Bar (2)", "1:Bar (3)"],
            assessment.Duplicates.Select(duplicate => duplicate.ShapeName));
        Assert.Equal([2, 3], assessment.Duplicates.Select(duplicate => duplicate.CollectionIndex));
    }

    [Fact]
    public void A_non_owned_shape_with_a_similar_name_is_never_a_duplicate()
    {
        ShapeOwnershipAssessment assessment = Classify(
            Scene(),
            Shape("Plan Q3", TagFor("Plan Q3"), 1),
            Shape("Plan Q3 (2)", TagFor("Plan Q3"), 2));

        Assert.Empty(assessment.Duplicates);
        Assert.Empty(assessment.UnexplainedDamagedNames);
    }

    [Fact]
    public void A_valid_owned_survivor_is_never_unexplained()
    {
        ShapeOwnershipAssessment assessment = Classify(
            Scene("1:Bar"),
            Shape("1:Bar", TagFor("1:Bar"), 1));

        Assert.Empty(assessment.Duplicates);
        Assert.Empty(assessment.UnexplainedDamagedNames);
    }

    [Fact]
    public void A_prefix_tagged_shape_outside_the_contract_namespace_is_ignored()
    {
        ShapeOwnershipAssessment assessment = Classify(
            Scene(),
            Shape("Plan Q3", TagFor("something-else"), 1));

        Assert.Empty(assessment.Duplicates);
        Assert.Empty(assessment.UnexplainedDamagedNames);
    }

    [Fact]
    public void A_null_scene_identifier_set_defers_every_duplicate_and_fabricates_nothing()
    {
        ShapeOwnershipAssessment assessment = Classify(
            null,
            Shape("1:Bar", TagFor("1:Bar"), 1),
            Shape("1:Bar (2)", TagFor("1:Bar"), 2),
            Shape("1:Bar (3)", TagFor("1:Bar"), 3));

        Assert.Empty(assessment.Duplicates);
        Assert.Equal(2, assessment.DeferredDuplicateChecks);
        Assert.Equal(["1:Bar (2)", "1:Bar (3)"], assessment.UnexplainedDamagedNames);
    }

    [Fact]
    public void A_duplicate_finding_carries_the_survivor_name_expected_tag_and_both_indices()
    {
        ShapeOwnershipAssessment assessment = Classify(
            Scene("1:Bar"),
            Shape("1:Bar", TagFor("1:Bar"), 1),
            Shape("1:Bar (2)", TagFor("1:Bar"), 2));

        OwnedShapeDuplicateFinding duplicate = Assert.Single(assessment.Duplicates);
        Assert.Equal("1:Bar", duplicate.SurvivorName);
        Assert.Equal(TagFor("1:Bar"), duplicate.ExpectedTag);
        Assert.Equal(2, duplicate.CollectionIndex);
        Assert.Equal(1, duplicate.SurvivorCollectionIndex);
    }

    [Fact]
    public void Duplicates_are_ordered_by_shape_name_then_collection_index()
    {
        ShapeOwnershipAssessment assessment = Classify(
            Scene("2:Bar", "1:Bar"),
            Shape("2:Bar (2)", TagFor("2:Bar"), 4),
            Shape("1:Bar (2)", TagFor("1:Bar"), 3),
            Shape("2:Bar", TagFor("2:Bar"), 1),
            Shape("1:Bar", TagFor("1:Bar"), 2));

        Assert.Equal(
            ["1:Bar (2)", "2:Bar (2)"],
            assessment.Duplicates.Select(duplicate => duplicate.ShapeName));
    }

    [Fact]
    public void A_second_classification_after_the_duplicate_is_removed_is_empty()
    {
        ShapeOwnershipAssessment first = Classify(
            Scene("1:Bar"),
            Shape("1:Bar", TagFor("1:Bar"), 1),
            Shape("1:Bar (2)", TagFor("1:Bar"), 2));
        _ = Assert.Single(first.Duplicates);

        ShapeOwnershipAssessment second = Classify(
            Scene("1:Bar"),
            Shape("1:Bar", TagFor("1:Bar"), 1));

        Assert.Empty(second.Duplicates);
        Assert.Empty(second.UnexplainedDamagedNames);
        Assert.Equal(0, second.DeferredDuplicateChecks);
    }

    /// <summary>
    /// An owned shape whose alternative text was cleared cannot prove a tag, so it is never a
    /// duplicate and keeps the checker's report-only damage finding.
    /// </summary>
    [Fact]
    public void An_owned_shape_with_no_alternative_text_is_reported_as_unexplained()
    {
        ShapeOwnershipAssessment assessment = Classify(
            Scene(),
            Shape("1:Bar", null, 1));

        Assert.Empty(assessment.Duplicates);
        Assert.Equal(["1:Bar"], assessment.UnexplainedDamagedNames);
    }

    /// <summary>
    /// The prefix, not the name alone, makes a text an ownership tag: a user description
    /// without it is neither a duplicate nor damage.
    /// </summary>
    [Fact]
    public void An_owned_shape_whose_alternative_text_is_a_user_description_is_not_damaged()
    {
        ShapeOwnershipAssessment assessment = Classify(
            Scene(),
            Shape("1:Bar", "Q3 review copy", 1));

        Assert.Empty(assessment.Duplicates);
        Assert.Empty(assessment.UnexplainedDamagedNames);
    }

    /// <summary>
    /// An empty alternative text is a blank tag rather than a user description, so the shape is
    /// reported as unexplained damage and is never deleted.
    /// </summary>
    [Fact]
    public void An_owned_shape_with_an_empty_alternative_text_is_reported_as_unexplained()
    {
        ShapeOwnershipAssessment assessment = Classify(
            Scene(),
            Shape("1:Bar", string.Empty, 1));

        Assert.Empty(assessment.Duplicates);
        Assert.Equal(["1:Bar"], assessment.UnexplainedDamagedNames);
    }

    /// <summary>
    /// Two scene identifiers that collide on one tag cannot prove which entity a shape belongs
    /// to, so the group stays report-only rather than becoming a duplicate.
    /// </summary>
    [Fact]
    public void A_tag_two_scene_identifiers_produce_cannot_prove_a_duplicate()
    {
        ShapeOwnershipAssessment assessment = ShapeOwnershipClassifier.Classify(
            [
                Shape("1:Bar", "tag:collision", 1),
                Shape("1:Bar (2)", "tag:collision", 2),
            ],
            _prefix,
            static _ => "tag:collision",
            IsOwnedName,
            Scene("collision-a", "collision-b"));

        Assert.Empty(assessment.Duplicates);
    }

    /// <summary>
    /// The delete requires a strictly higher collection index: a repeated index cannot say
    /// which of the shapes is the entity's shape, so neither may be removed.
    /// </summary>
    [Fact]
    public void Two_shapes_at_the_same_collection_index_are_not_duplicates()
    {
        ShapeOwnershipAssessment assessment = Classify(
            Scene("1:Bar"),
            Shape("1:Bar", TagFor("1:Bar"), 1),
            Shape("1:Bar", TagFor("1:Bar"), 1));

        Assert.Empty(assessment.Duplicates);
    }

    /// <summary>
    /// The owned-name predicate is part of the proof: a shape outside the contract namespace is
    /// never a duplicate, even when its text happens to be a real scene tag.
    /// </summary>
    [Fact]
    public void A_non_owned_name_carrying_a_real_scene_tag_is_ignored()
    {
        ShapeOwnershipAssessment assessment = Classify(
            Scene("Plan Q3"),
            Shape("Plan Q3", TagFor("Plan Q3"), 1),
            Shape("Plan Q3 (2)", TagFor("Plan Q3"), 2));

        Assert.Empty(assessment.Duplicates);
        Assert.Empty(assessment.UnexplainedDamagedNames);
    }

    /// <summary>
    /// The duplicate order is shape name first, then collection index. The two orders disagree
    /// here - two duplicates share a name at indices 9 and 6, and a later name sits at index 4 -
    /// so a comparator that drops either component reports a different sequence.
    /// </summary>
    [Fact]
    public void Duplicates_are_ordered_by_name_then_index_when_the_two_orders_disagree()
    {
        ShapeOwnershipAssessment assessment = Classify(
            Scene("A:Bar", "B:Bar", "C:Bar"),
            Shape("A:Bar", TagFor("A:Bar"), 8),
            Shape("Dup:Shape", TagFor("A:Bar"), 9),
            Shape("B:Bar", TagFor("B:Bar"), 5),
            Shape("Dup:Shape", TagFor("B:Bar"), 6),
            Shape("C:Bar", TagFor("C:Bar"), 3),
            Shape("Other:Shape", TagFor("C:Bar"), 4));

        Assert.Equal(
            [6, 9, 4],
            assessment.Duplicates.Select(duplicate => duplicate.CollectionIndex));
    }

    /// <summary>
    /// The unexplained names are ordered by name, not by observation order or collection index:
    /// the observations arrive C, A, B at indices 1, 2, 3.
    /// </summary>
    [Fact]
    public void Unexplained_names_are_ordered_by_name_then_index_when_the_two_orders_disagree()
    {
        ShapeOwnershipAssessment assessment = Classify(
            Scene(),
            Shape("C:Missing", string.Empty, 1),
            Shape("A:Missing", string.Empty, 2),
            Shape("B:Missing", string.Empty, 3));

        Assert.Equal(
            ["A:Missing", "B:Missing", "C:Missing"],
            assessment.UnexplainedDamagedNames);
    }

    [Fact]
    public void Classify_rejects_null_observations()
    {
        // The parameter name is asserted, not just the exception type: with the guard removed,
        // the collection-expression spread throws ArgumentNullException for a different
        // parameter, so a type-only assertion passes and the guard can be deleted with every
        // test still green (the same measured failure ConfigIntegrityPlanTests documents).
        ArgumentNullException thrown = Assert.Throws<ArgumentNullException>(() =>
            ShapeOwnershipClassifier.Classify(
                null!,
                _prefix,
                TagFor,
                IsOwnedName,
                Scene()));

        Assert.Equal("observations", thrown.ParamName);
    }

    [Fact]
    public void Classify_rejects_a_null_tag_function()
    {
        _ = Assert.Throws<ArgumentNullException>(() =>
            ShapeOwnershipClassifier.Classify(
                [],
                _prefix,
                null!,
                IsOwnedName,
                Scene()));
    }

    [Fact]
    public void Classify_rejects_a_null_owned_name_function()
    {
        _ = Assert.Throws<ArgumentNullException>(() =>
            ShapeOwnershipClassifier.Classify(
                [],
                _prefix,
                TagFor,
                null!,
                Scene()));
    }

    [Fact]
    public void Classify_rejects_a_blank_ownership_prefix()
    {
        _ = Assert.Throws<ArgumentException>(() =>
            ShapeOwnershipClassifier.Classify(
                [],
                "   ",
                TagFor,
                IsOwnedName,
                Scene()));
    }
}
