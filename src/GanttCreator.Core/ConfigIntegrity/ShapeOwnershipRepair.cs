using System.Globalization;

namespace GanttCreator.Core.ConfigIntegrity;

/// <summary>One observed worksheet shape, in the host's collection order.</summary>
/// <param name="Name">The live shape name.</param>
/// <param name="AlternativeText">The live alternative text, or <see langword="null"/> when none.</param>
/// <param name="CollectionIndex">The shape's 1-based position in the worksheet's collection.</param>
/// <remarks>
/// The observation carries no geometry or type by design: ADR-0019's 2026-12-09 amendment
/// defines the duplicate proof from the name, the two alternative texts, and the last accepted
/// scene identifiers, and the guide forbids inferring anything else from a name.
/// </remarks>
public sealed record ShapeOwnershipObservation(
    string Name,
    string? AlternativeText,
    int CollectionIndex);

/// <summary>One strictly proven duplicate copy of an owned shape.</summary>
/// <param name="ShapeName">The live duplicate's exact name.</param>
/// <param name="SurvivorName">The name of the unique, provably owned original.</param>
/// <param name="ExpectedTag">The survivor's ownership tag, which the duplicate also carries.</param>
public sealed record OwnedShapeDuplicateFinding(
    string ShapeName,
    string SurvivorName,
    string ExpectedTag);

/// <summary>The deterministic result of classifying shape observations for the duplicate proof.</summary>
/// <param name="Duplicates">The proven duplicates, ordered by shape name then collection index.</param>
/// <param name="UnexplainedDamagedNames">
/// The damaged candidates that could not pass the strict proof, ordered by name then collection
/// index. Each keeps its existing report-only finding and is never deleted.
/// </param>
/// <param name="DeferredDuplicateChecks">
/// How many damaged candidates could not be evaluated because no accepted scene identifier set
/// was available. A deferred proof fabricates no duplicate.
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
/// Applies ADR-0019's strict cross-shape duplicate proof (Option C, amendment 2026-12-09).
/// </summary>
/// <remarks>
/// <para>
/// A candidate is a duplicate only when every one of the five conditions holds:
/// </para>
/// <list type="number">
/// <item><description>
/// its name is exactly <c>"{survivorName} ({n})"</c>, one ASCII space, ASCII parentheses,
/// and a decimal <c>n</c> of at least 2;
/// </description></item>
/// <item><description>exactly one observation carries the survivor's name;</description></item>
/// <item><description>
/// the survivor's alternative text equals the tag recomputed from its own name and the
/// survivor's name is in the contract's owned-name namespace;
/// </description></item>
/// <item><description>the candidate's alternative text equals the survivor's, ordinally;</description></item>
/// <item><description>
/// the candidate's name is absent from the last accepted scene primitive identifier set, and
/// that set is not null.
/// </description></item>
/// </list>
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
    /// <summary>Classifies shape observations for the strict duplicate proof.</summary>
    /// <param name="observations">The observed shapes, in host collection order.</param>
    /// <param name="ownershipPrefix">The ownership tag prefix every owned shape's text starts with.</param>
    /// <param name="tagForPrimitiveId">Builds the tag a primitive identifier's own name must carry.</param>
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

        // Survivor uniqueness is a property of the whole observation set: a name carried twice
        // cannot prove which shape is the original, so no candidate may use either one.
        Dictionary<string, List<ShapeOwnershipObservation>> byName = new(StringComparer.Ordinal);
        foreach (ShapeOwnershipObservation observation in all)
        {
            if (string.IsNullOrWhiteSpace(observation.Name))
            {
                continue;
            }

            if (!byName.TryGetValue(observation.Name, out List<ShapeOwnershipObservation>? list))
            {
                list = [];
                byName[observation.Name] = list;
            }

            list.Add(observation);
        }

        List<(OwnedShapeDuplicateFinding Finding, int CollectionIndex)> duplicates = [];
        List<(string Name, int CollectionIndex)> unexplained = [];
        int deferred = 0;

        foreach (ShapeOwnershipObservation observation in all)
        {
            string name = observation.Name;
            if (string.IsNullOrWhiteSpace(name) || !isOwnedName(name))
            {
                // Outside the contract namespace: never a candidate, survivor, or unexplained name.
                continue;
            }

            string? alternativeText = observation.AlternativeText;
            bool carriesPrefix = alternativeText is not null
                && alternativeText.StartsWith(ownershipPrefix, StringComparison.Ordinal);
            bool blankText = string.IsNullOrWhiteSpace(alternativeText);

            // The same damage predicate the checker reports: a blank tag or a prefixed text that
            // does not equal this name's own tag. A user description without the prefix is not
            // damage and must never enter the proof.
            if (!blankText && !carriesPrefix)
            {
                continue;
            }

            if (string.Equals(alternativeText, tagForPrimitiveId(name), StringComparison.Ordinal))
            {
                continue;
            }

            if (!TryParseCopyName(name, out string survivorName))
            {
                unexplained.Add((name, observation.CollectionIndex));
                continue;
            }

            if (expectedPrimitiveIds is null)
            {
                // Null expected ids always defer: never throw, never fabricate a duplicate.
                deferred++;
                unexplained.Add((name, observation.CollectionIndex));
                continue;
            }

            if (!byName.TryGetValue(survivorName, out List<ShapeOwnershipObservation>? survivors)
                || survivors.Count != 1)
            {
                unexplained.Add((name, observation.CollectionIndex));
                continue;
            }

            ShapeOwnershipObservation survivor = survivors[0];
            string? survivorText = survivor.AlternativeText;
            string survivorTag = tagForPrimitiveId(survivorName);
            if (!isOwnedName(survivorName)
                || string.IsNullOrWhiteSpace(survivorText)
                || !string.Equals(survivorText, survivorTag, StringComparison.Ordinal))
            {
                // A survivor that cannot prove its own ownership cannot authorise a delete.
                unexplained.Add((name, observation.CollectionIndex));
                continue;
            }

            if (!string.Equals(alternativeText, survivorText, StringComparison.Ordinal))
            {
                unexplained.Add((name, observation.CollectionIndex));
                continue;
            }

            if (expectedPrimitiveIds.Contains(name))
            {
                // The current scene references this name, so it is not a stray copy.
                unexplained.Add((name, observation.CollectionIndex));
                continue;
            }

            duplicates.Add((new OwnedShapeDuplicateFinding(name, survivorName, survivorTag), observation.CollectionIndex));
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
    /// Parses Excel's copy name <c>"{survivorName} ({n})"</c>, requiring one ASCII space, ASCII
    /// parentheses, and a decimal <c>n</c> of at least 2.
    /// </summary>
    /// <param name="candidateName">The live candidate name.</param>
    /// <param name="survivorName">The parsed survivor name when the form matches.</param>
    /// <returns><see langword="true"/> when the name is an exact Excel copy name.</returns>
    /// <remarks>
    /// The last <c>" ("</c> is the separator, so a copy of a copy parses to the immediate
    /// survivor. The parser is frozen by the live <c>Shape.Copy()</c> proof; if the host produces
    /// a different suffix, this method is the one place to correct.
    /// </remarks>
    private static bool TryParseCopyName(string candidateName, out string survivorName)
    {
        survivorName = string.Empty;
        if (!candidateName.EndsWith(')'))
        {
            return false;
        }

        int open = candidateName.LastIndexOf(" (", StringComparison.Ordinal);
        if (open <= 0 || open + 2 >= candidateName.Length - 1)
        {
            return false;
        }

        ReadOnlySpan<char> digits = candidateName.AsSpan(open + 2, candidateName.Length - open - 3);
        foreach (char character in digits)
        {
            if (character is < '0' or > '9')
            {
                return false;
            }
        }

        if (!int.TryParse(digits, NumberStyles.None, CultureInfo.InvariantCulture, out int ordinal)
            || ordinal < 2)
        {
            return false;
        }

        survivorName = candidateName[..open];
        return true;
    }
}
