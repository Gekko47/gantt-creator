namespace GanttCreator.Core.ConfigIntegrity;

/// <summary>One observed worksheet shape, in the host's collection order.</summary>
/// <param name="Name">The live shape name.</param>
/// <param name="AlternativeText">The live alternative text, or <see langword="null"/> when none.</param>
/// <param name="CollectionIndex">The shape's 1-based position in the worksheet's collection.</param>
/// <remarks>
/// The observation carries no geometry or type by design. ADR-0019's 2026-12-11 amendment
/// defines the duplicate proof from the ownership tag and the host collection index alone: the
/// live host preserves a custom shape name through copy/paste, so two shapes can carry the same
/// name and the name can never identify which one to delete.
/// </remarks>
public sealed record ShapeOwnershipObservation(
    string Name,
    string? AlternativeText,
    int CollectionIndex);

/// <summary>One strictly proven duplicate copy of an owned shape.</summary>
/// <param name="ShapeName">The duplicate's live name. It may equal <paramref name="SurvivorName"/>.</param>
/// <param name="SurvivorName">The lowest-index shape carrying the same contract tag.</param>
/// <param name="ExpectedTag">The ownership tag both shapes carry.</param>
/// <param name="CollectionIndex">
/// The duplicate's 1-based host collection index, which is the position
/// <c>Shapes.Item(index)</c> resolves and the only identifier the delete may use.
/// </param>
/// <param name="SurvivorCollectionIndex">
/// The survivor's 1-based host collection index. A delete is permitted only when
/// <paramref name="CollectionIndex"/> is greater than this value.
/// </param>
public sealed record OwnedShapeDuplicateFinding(
    string ShapeName,
    string SurvivorName,
    string ExpectedTag,
    int CollectionIndex,
    int SurvivorCollectionIndex);

/// <summary>The deterministic result of classifying shape observations for the duplicate proof.</summary>
/// <param name="Duplicates">The proven duplicates, ordered by shape name then collection index.</param>
/// <param name="UnexplainedDamagedNames">
/// The damaged candidates that could not pass the strict proof, ordered by name then collection
/// index. Each keeps its existing report-only finding and is never deleted.
/// </param>
/// <param name="DeferredDuplicateChecks">
/// How many duplicate candidates could not be evaluated because no accepted scene identifier set
/// was available, or because the shared tag belongs to no accepted scene entity (or to more than
/// one), so no survivor can be proven. A deferred proof fabricates no duplicate.
/// </param>
public sealed record ShapeOwnershipAssessment(
    IReadOnlyList<OwnedShapeDuplicateFinding> Duplicates,
    IReadOnlyList<string> UnexplainedDamagedNames,
    int DeferredDuplicateChecks)
{
    private static readonly IReadOnlyList<OwnedShapeDuplicateFinding> _emptyDuplicates = [];
    private static readonly IReadOnlyList<string> _emptyNames = [];

    /// <summary>Creates the empty assessment: no duplicates, nothing unexplained, nothing deferred.</summary>
    /// <returns>The empty assessment.</returns>
    public static ShapeOwnershipAssessment None() => new(_emptyDuplicates, _emptyNames, 0);
}

/// <summary>
/// Applies ADR-0019's strict cross-shape duplicate proof (Option C, amendment 2026-12-11:
/// positional identity).
/// </summary>
/// <remarks>
/// <para>
/// A candidate is a duplicate only when all of the following hold:
/// </para>
/// <list type="number">
/// <item><description>
/// it carries the same contract tag as at least one other observed shape, compared ordinally,
/// with no regard for either shape's name or name suffix;
/// </description></item>
/// <item><description>
/// that tag is produced by exactly one primitive identifier in the last accepted scene, so the
/// scene can account for one and only one entity carrying it;
/// </description></item>
/// <item><description>
/// its host collection index is greater than the lowest index in its tag group; the lowest-index
/// shape is the survivor and every higher-index shape sharing the tag is a duplicate candidate.
/// </description></item>
/// </list>
/// <para>
/// Retaining the survivor means the scene entity's shape remains on the sheet, so deleting a
/// higher-index duplicate cannot remove a visible entity or change its geometry. A shape whose
/// tag is absent from the last accepted scene is never a duplicate. When no scene identifier set
/// is available every candidate defers; the proof never fabricates one.
/// </para>
/// <para>
/// The classifier is pure Core: it never names the <c>GanttCreator.</c> tag literal and never
/// reads an Office name rule. The caller supplies the prefix, the tag factory, and the public
/// owned-name predicate, so the Core project stays Office-free (ADR-0019 D5).
/// </para>
/// <para>
/// A shape whose alternative text starts with the ownership prefix but whose name fails the
/// owned-name predicate is outside the contract namespace and is ignored entirely: it is never a
/// duplicate, a survivor, or an unexplained name. A shape whose alternative text is a user
/// description without the prefix is likewise never observed as damage.
/// </para>
/// </remarks>
public static class ShapeOwnershipClassifier
{
    /// <summary>Classifies shape observations for the strict positional duplicate proof.</summary>
    /// <param name="observations">The observed shapes, in host collection order.</param>
    /// <param name="ownershipPrefix">The ownership tag prefix every owned shape's text starts with.</param>
    /// <param name="tagForPrimitiveId">Builds the tag a scene primitive identifier produces.</param>
    /// <param name="isOwnedName">Whether a name belongs to the contract's owned-name namespace.</param>
    /// <param name="expectedPrimitiveIds">
    /// The last accepted scene primitive identifiers, or <see langword="null"/> when no render has
    /// been accepted. A null set defers every duplicate check and never fabricates one.
    /// </param>
    /// <returns>The deterministic assessment.</returns>
    /// <exception cref="ArgumentNullException">
    /// <paramref name="observations"/>, <paramref name="tagForPrimitiveId"/>, or
    /// <paramref name="isOwnedName"/> is null.
    /// </exception>
    /// <exception cref="ArgumentException"><paramref name="ownershipPrefix"/> is blank.</exception>
    public static ShapeOwnershipAssessment Classify(
        IEnumerable<ShapeOwnershipObservation> observations,
        string ownershipPrefix,
        Func<string, string> tagForPrimitiveId,
        Func<string, bool> isOwnedName,
        IReadOnlySet<string>? expectedPrimitiveIds)
    {
        ArgumentNullException.ThrowIfNull(observations);
        ArgumentException.ThrowIfNullOrWhiteSpace(ownershipPrefix);
        ArgumentNullException.ThrowIfNull(tagForPrimitiveId);
        ArgumentNullException.ThrowIfNull(isOwnedName);

        ShapeOwnershipObservation[] all = [.. observations];

        // Count how many scene identifiers produce each tag. A tag that one scene identifier
        // produces identifies exactly one entity; zero means the tag belongs to no accepted
        // entity, and more than one (a hash collision) cannot prove which entity is meant.
        Dictionary<string, int> sceneIdentifiersByTag = new(StringComparer.Ordinal);
        if (expectedPrimitiveIds is not null)
        {
            foreach (string primitiveId in expectedPrimitiveIds)
            {
                string sceneTag = tagForPrimitiveId(primitiveId);
                sceneIdentifiersByTag[sceneTag] = sceneIdentifiersByTag.TryGetValue(sceneTag, out int count)
                    ? count + 1
                    : 1;
            }
        }

        // Group the shapes that carry a contract tag by the tag itself. The host preserves a
        // custom name through copy/paste, so grouping by name (or parsing a " (n)" suffix)
        // cannot see a real duplicate; the tag is the only identity that survives the copy.
        Dictionary<string, List<ShapeOwnershipObservation>> byTag = new(StringComparer.Ordinal);
        foreach (ShapeOwnershipObservation observation in all)
        {
            if (!IsTaggedContractShape(observation, ownershipPrefix, isOwnedName))
            {
                continue;
            }

            string tag = observation.AlternativeText!;
            if (!byTag.TryGetValue(tag, out List<ShapeOwnershipObservation>? group))
            {
                group = [];
                byTag[tag] = group;
            }

            group.Add(observation);
        }

        List<(OwnedShapeDuplicateFinding Finding, int CollectionIndex)> duplicates = [];
        HashSet<ShapeOwnershipObservation> provenDuplicates = [];
        int deferred = 0;

        foreach ((string tag, List<ShapeOwnershipObservation> group) in byTag)
        {
            if (group.Count < 2)
            {
                // One shape carrying a tag is the entity itself, never a duplicate.
                continue;
            }

            if (expectedPrimitiveIds is null)
            {
                // Null expected ids always defer: never throw, never fabricate a duplicate.
                deferred += group.Count - 1;
                continue;
            }

            if (!sceneIdentifiersByTag.TryGetValue(tag, out int sceneIdentifierCount)
                || sceneIdentifierCount != 1)
            {
                // The tag belongs to no accepted scene entity, or to more than one; neither can
                // prove which shape is the entity's shape. Deferred (CR03): an exact copy whose
                // tag matches its own name is neither unexplained nor proven, so without this
                // count the command would report nothing to repair. A refresh/reconcile may
                // resolve the group; the proof itself fabricates no duplicate.
                deferred += group.Count - 1;
                continue;
            }

            group.Sort(static (left, right) => left.CollectionIndex.CompareTo(right.CollectionIndex));
            ShapeOwnershipObservation survivor = group[0];
            for (int index = 1; index < group.Count; index++)
            {
                ShapeOwnershipObservation candidate = group[index];
                if (candidate.CollectionIndex <= survivor.CollectionIndex)
                {
                    // Defensive: the group is sorted ascending, so every later shape is higher.
                    continue;
                }

                duplicates.Add((
                    new OwnedShapeDuplicateFinding(
                        candidate.Name,
                        survivor.Name,
                        tag,
                        candidate.CollectionIndex,
                        survivor.CollectionIndex),
                    candidate.CollectionIndex));
                _ = provenDuplicates.Add(candidate);
            }
        }

        // Unexplained names keep the checker's damage predicate: a blank tag, or a prefixed text
        // that is not the tag this shape's own name would produce. A proven duplicate is excluded
        // because the command removes its report-only finding; every other damaged shape stays
        // report-only and is never deleted.
        List<(string Name, int CollectionIndex)> unexplained = [];
        foreach (ShapeOwnershipObservation observation in all)
        {
            string name = observation.Name;
            if (string.IsNullOrWhiteSpace(name) || !isOwnedName(name))
            {
                continue;
            }

            string? alternativeText = observation.AlternativeText;
            bool carriesPrefix = alternativeText is not null
                && alternativeText.StartsWith(ownershipPrefix, StringComparison.Ordinal);
            bool blankText = string.IsNullOrWhiteSpace(alternativeText);
            if (!blankText && !carriesPrefix)
            {
                continue;
            }

            if (string.Equals(alternativeText, tagForPrimitiveId(name), StringComparison.Ordinal))
            {
                continue;
            }

            if (provenDuplicates.Contains(observation))
            {
                continue;
            }

            unexplained.Add((name, observation.CollectionIndex));
        }

        duplicates.Sort(static (left, right) =>
        {
            int byShapeName = string.CompareOrdinal(left.Finding.ShapeName, right.Finding.ShapeName);
            return byShapeName != 0 ? byShapeName : left.CollectionIndex.CompareTo(right.CollectionIndex);
        });

        unexplained.Sort(static (left, right) =>
        {
            int byName = string.CompareOrdinal(left.Name, right.Name);
            return byName != 0 ? byName : left.CollectionIndex.CompareTo(right.CollectionIndex);
        });

        return new ShapeOwnershipAssessment(
            [.. duplicates.Select(entry => entry.Finding)],
            [.. unexplained.Select(entry => entry.Name)],
            deferred);
    }

    /// <summary>
    /// Whether an observation can participate in the duplicate proof: a contract-named shape
    /// whose alternative text is non-blank and carries the ownership prefix.
    /// </summary>
    /// <param name="observation">The observation to test.</param>
    /// <param name="ownershipPrefix">The ownership tag prefix.</param>
    /// <param name="isOwnedName">Whether the name belongs to the contract's owned-name namespace.</param>
    /// <returns><see langword="true"/> when the shape carries a contract tag.</returns>
    private static bool IsTaggedContractShape(
        ShapeOwnershipObservation observation,
        string ownershipPrefix,
        Func<string, bool> isOwnedName)
    {
        if (string.IsNullOrWhiteSpace(observation.Name) || !isOwnedName(observation.Name))
        {
            return false;
        }

        string? alternativeText = observation.AlternativeText;
        return !string.IsNullOrWhiteSpace(alternativeText)
            && alternativeText.StartsWith(ownershipPrefix, StringComparison.Ordinal);
    }
}
