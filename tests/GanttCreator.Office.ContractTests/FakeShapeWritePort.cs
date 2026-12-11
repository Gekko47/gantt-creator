using System.Globalization;
using GanttCreator.Core;
using GanttCreator.Core.Scene;

namespace GanttCreator.Office.ContractTests;

/// <summary>
/// An in-memory <see cref="IShapeWritePort"/> that records the calls a
/// reconciliation makes, so R4.7's contract is provable without Excel.
/// </summary>
/// <remarks>
/// The fake models the host's behaviour that reconciliation actually depends on:
/// a create makes an identifier owned, a delete removes it, and a second
/// <see cref="ListOwned"/> reports the converged set. That is what lets the
/// idempotence pin be a two-step test rather than a single assertion.
/// </remarks>
internal sealed class FakeShapeWritePort : IShapeWritePort
{
    private readonly SortedSet<string> _owned = new(StringComparer.Ordinal);

    /// <summary>
    /// Every shape the host is modelled to hold, owned or not, keyed by name.
    /// </summary>
    /// <remarks>
    /// <para>
    /// Added by R4.8. Before this row the fake modelled <em>only</em> the owned set,
    /// which made the entire preservation guarantee untestable rather than merely
    /// untested: with no representation of an unowned shape, a reconciler that
    /// deleted the entire worksheet — every user shape, every annotation — produced
    /// the same green result as one that preserved them, because
    /// <see cref="Delete"/> only ever had owned identifiers to remove. The
    /// preservation tests were passing <em>vacuously</em>.
    /// </para>
    /// <para>
    /// The point of the dictionary is that a sentinel is a real member of the host
    /// that <see cref="ListOwned"/> must exclude and that <see cref="Delete"/> /
    /// <see cref="Update"/> must refuse. That is the whole contract, and it can
    /// only fail if the sentinel is reachable.
    /// </para>
    /// </remarks>
    private readonly Dictionary<string, FakeShape> _shapes = new(StringComparer.Ordinal);

    /// <summary>Gets one entry per port call, in the order the executor made it.</summary>
    public List<string> Calls { get; } = [];

    /// <summary>
    /// The shape request last written for each primitive, so a test can assert
    /// on a shape's GEOMETRY.
    /// </summary>
    /// <remarks>
    /// The fake recorded the shape's name and its ownership tag, and nothing
    /// about where the shape was put. A test that could not see the geometry
    /// could not tell whether the title sat in the reserved row or over the
    /// header - which is the whole question the live title's placement turns on.
    /// </remarks>
    public Dictionary<string, OfficeShapeRequest> Requests { get; } = new(StringComparer.Ordinal);

    /// <summary>
    /// Gets the shape-mutating calls only, in order — the create, update, and
    /// delete calls, excluding the reads and the z-order pass.
    /// </summary>
    /// <remarks>
    /// Filtered by method name rather than by "not ZOrder", because
    /// <c>ListOwned</c> is a call too and a reconciliation legitimately makes
    /// one before its writes.
    /// </remarks>
    public IReadOnlyList<string> ShapeCalls =>
        [..
            Calls.Where(call =>
                call.StartsWith("Create", StringComparison.Ordinal)
                || call.StartsWith("Update", StringComparison.Ordinal)
                || call.StartsWith("Delete", StringComparison.Ordinal))];

    /// <summary>Gets the z-order list each call received, in order.</summary>
    public List<IReadOnlyList<string>> ZOrderLists { get; } = [];

    /// <summary>How many times <see cref="ListOwned"/> was called.</summary>
    public int ListOwnedCallCount { get; private set; }

    /// <summary>
    /// A refusal to return from the named call, keyed by method name then by the
    /// identifier or the ordinal of the call.
    /// </summary>
    /// <remarks>
    /// Keyed flexibly on purpose: the "stop on the third create" test and the
    /// "refuse this identifier" test are different shapes of failure injection,
    /// and a single string key expresses both without two fake types.
    /// </remarks>
    public Dictionary<string, ShapeWriteRefusal?> Refusals { get; } = new(StringComparer.Ordinal);

    /// <summary>Seeds the owned set, as a previous refresh would have left it.</summary>
    /// <param name="identifiers">The identifiers the host already holds.</param>
    public FakeShapeWritePort Owned(params string[] identifiers)
    {
        foreach (string identifier in identifiers)
        {
            _owned.Add(identifier);
            _shapes[identifier] = FakeShape.ForPrimitive(identifier);
        }

        return this;
    }

    /// <summary>
    /// Seeds an unowned shape — a user's own drawing, annotation, or pasted object —
    /// which a refresh must leave completely alone.
    /// </summary>
    /// <param name="name">The shape's name, which may or may not collide with an identifier.</param>
    /// <param name="alternativeText">
    /// The shape's alternative text. <see langword="null"/> models a shape with none,
    /// which is the common case for user-drawn content.
    /// </param>
    /// <returns>This fake, for chaining.</returns>
    /// <remarks>
    /// <para>
    /// The sentinel is registered in <see cref="_shapes"/> but deliberately NOT in
    /// <c>_owned</c>: that asymmetry is the test. A reconciler must reach it through
    /// <see cref="ListOwned"/> and never find it.
    /// </para>
    /// <para>
    /// <b>A name collision REPLACES rather than adds.</b> Writing this after
    /// <see cref="Owned"/> for the same name models what Excel actually holds: shape
    /// names are unique per worksheet, so there is no such thing as an owned shape
    /// and a user shape side by side under one name. The realistic case is that a
    /// user shape occupies the name the chart once used — the chart's own shape was
    /// deleted, or the user copied one out and retyped its name — and the entry is
    /// now unowned. Seeding both and expecting two shapes would model a host state
    /// Excel cannot produce, and the resulting test would assert fiction.
    /// </para>
    /// </remarks>
    public FakeShapeWritePort Unowned(string name, string? alternativeText = null)
    {
        _shapes[name] = new FakeShape(name, alternativeText, Owned: false);
        _owned.Remove(name);
        return this;
    }

    /// <summary>
    /// Seeds a shape that carries a <em>valid</em> ownership tag, but for some other
    /// primitive — the R4.8 D1 near-miss that a prefix-only filter would misclassify.
    /// </summary>
    /// <param name="name">The shape's name as the host holds it.</param>
    /// <param name="taggedFor">The primitive whose tag it wrongly carries.</param>
    /// <returns>This fake, for chaining.</returns>
    public FakeShapeWritePort TaggedFor(string name, string taggedFor)
    {
        _shapes[name] = new FakeShape(name, ShapeOwnershipTag.ForPrimitiveId(taggedFor), Owned: false);
        _owned.Remove(name);
        return this;
    }

    /// <summary>
    /// Every shape the host is modelled to hold, owned or not, in insertion order —
    /// the state a preservation assertion compares against.
    /// </summary>
    public IReadOnlyList<string> AllShapeNames => [.. _shapes.Keys];

    /// <summary>
    /// The alternative text of a shape still on the worksheet, or <see langword="null"/>
    /// when no shape by that name remains.
    /// </summary>
    /// <param name="name">The shape's name.</param>
    /// <returns>The modelled alternative text, or <see langword="null"/>.</returns>
    public string? AlternativeTextOf(string name) =>
        _shapes.TryGetValue(name, out FakeShape? shape) ? shape.AlternativeText : null;

    /// <summary>
    /// Whether a shape with this name is still on the worksheet at all — the
    /// assertion a deleted sentinel fails.
    /// </summary>
    /// <param name="name">The shape's name.</param>
    /// <returns><see langword="true"/> when the shape survives.</returns>
    public bool Survives(string name) => _shapes.ContainsKey(name);

    /// <summary>One modelled worksheet shape, owned or unowned.</summary>
    /// <param name="Name">The shape's name.</param>
    /// <param name="AlternativeText">The shape's alternative text.</param>
    /// <param name="Owned">Whether it carries its own valid ownership tag.</param>
    private sealed record FakeShape(string Name, string? AlternativeText, bool Owned)
    {
        /// <summary>An owned shape stamped exactly as <c>ApplyOwnership</c> would.</summary>
        public static FakeShape ForPrimitive(string identifier) =>
            new(identifier, ShapeOwnershipTag.ForPrimitiveId(identifier), Owned: true);
    }

    public ShapeWriteOutcome Create(OfficeShapeRequest request)
    {
        Calls.Add("Create:" + request.PrimitiveId);
        if (RefusalFor("Create", request.PrimitiveId) is { } refusal)
        {
            return ShapeWriteOutcome.Refused(refusal);
        }

        if (_shapes.ContainsKey(request.PrimitiveId))
        {
            return ShapeWriteOutcome.Refused(ShapeWriteRefusal.AlreadyExists);
        }

        // A newly created shape is owned: the real adapter stamps Name and the
        // alternative-text tag, and that stamp is what makes the shape visible to
        // the next refresh's ListOwned(). Without it the shape would sit on the
        // sheet forever, indistinguishable from a user's own.
        _shapes[request.PrimitiveId] = FakeShape.ForPrimitive(request.PrimitiveId);
        _owned.Add(request.PrimitiveId);
        _ = DriftedGeometry.Remove(request.PrimitiveId);
        Requests[request.PrimitiveId] = request;

        return ShapeWriteOutcome.Ok();
    }

    public ShapeWriteOutcome Update(OfficeShapeRequest request)
    {
        Calls.Add("Update:" + request.PrimitiveId);
        if (RefusalFor("Update", request.PrimitiveId) is { } refusal)
        {
            return ShapeWriteOutcome.Refused(refusal);
        }

        // The real port refuses an update for an identifier it does not hold as an
        // OWNED shape (NotFound), and reconciliation must never be the reason that
        // happens. The check is the ownership filter, not name membership: a user
        // shape that happens to share an identifier is refused exactly as the
        // adapter refuses it (R4.8 D1).
        if (!CarriesOwnTag(request.PrimitiveId))
        {
            return ShapeWriteOutcome.Refused(ShapeWriteRefusal.NotFound);
        }

        // A write converges the shape, so a modelled drift is cleared — the next
        // verification must find it matching, exactly as the live host would.
        _ = DriftedGeometry.Remove(request.PrimitiveId);
        Requests[request.PrimitiveId] = request;
        return ShapeWriteOutcome.Ok();
    }

    /// <summary>
    /// The move-only update (ADR-0053). Recorded under its own call name so a test can
    /// prove a shape that only moved was moved rather than re-styled, which is the whole
    /// point of the scope.
    /// </summary>
    /// <param name="request">The scene's desired shape.</param>
    /// <returns>The typed result.</returns>
    /// <summary>
    /// The grouped-appearance calls this reconcile made, in order. A test asserts the
    /// grouping contract from this list; the fake does not model fill/line values.
    /// </summary>
    public List<IReadOnlyList<OfficeShapeRequest>> GroupAppearanceCalls { get; } = [];

    /// <summary>
    /// The identifiers the grouped pass is to report as still differing on geometry or
    /// content, or <see langword="null"/> to model a port that verifies nothing.
    /// </summary>
    /// <remarks>
    /// <para>
    /// The real port compares every member's live geometry and text while it preflights the
    /// grouped range, and returns the ones that still need the per-shape content write. The
    /// reconciler must dispatch <c>UpdateContent</c> only for those identifiers, so this knob
    /// is what lets a contract test prove both halves: an empty list means the group pass
    /// already converged the sheet and no per-shape call is made, while a listed identifier
    /// still receives exactly one.
    /// </para>
    /// <para>
    /// <see langword="null"/> is the default and keeps the pre-verification behaviour the older
    /// tests were written against — every appearance update is dispatched per shape. That
    /// default is deliberate: a fake that silently claimed "all converged" would make an
    /// untested reconciler look faster than it is.
    /// </para>
    /// </remarks>
    public IReadOnlyList<string>? MismatchedForGroup { get; set; }

    /// <inheritdoc />
    public ShapeGroupWriteOutcome ApplyGroupAppearance(IReadOnlyList<OfficeShapeRequest> requests)
    {
        ArgumentNullException.ThrowIfNull(requests);
        if (requests.Count == 0)
        {
            return ShapeGroupWriteOutcome.Ok();
        }

        GroupAppearanceCalls.Add([.. requests]);
        Calls.Add("ApplyGroupAppearance:" + string.Join('|', requests.Select(request => request.PrimitiveId)));
        return RefusalFor("ApplyGroupAppearance", requests[0].PrimitiveId) is { } refusal
            ? ShapeGroupWriteOutcome.Refused(requests[0].PrimitiveId, refusal)
            : ShapeGroupWriteOutcome.Ok(MismatchedForGroup);
    }

    /// <summary>
    /// The content half of the grouped update. Delegates to <see cref="Update"/> so the
    /// existing ownership and refusal model applies unchanged; the real port's difference
    /// is the style it does not repeat, which this fake does not model.
    /// </summary>
    /// <param name="request">The shape to update.</param>
    /// <returns>The typed result.</returns>
    public ShapeWriteOutcome UpdateContent(OfficeShapeRequest request) => Update(request);

    public ShapeWriteOutcome UpdateGeometry(OfficeShapeRequest request)
    {
        ArgumentNullException.ThrowIfNull(request);

        Calls.Add("UpdateGeometry:" + request.PrimitiveId);
        if (RefusalFor("UpdateGeometry", request.PrimitiveId) is { } refusal)
        {
            return ShapeWriteOutcome.Refused(refusal);
        }

        if (!CarriesOwnTag(request.PrimitiveId))
        {
            return ShapeWriteOutcome.Refused(ShapeWriteRefusal.NotFound);
        }

        _ = DriftedGeometry.Remove(request.PrimitiveId);
        Requests[request.PrimitiveId] = request;
        return ShapeWriteOutcome.Ok();
    }

    public ShapeWriteOutcome Delete(string primitiveId)
    {
        Calls.Add("Delete:" + primitiveId);
        if (RefusalFor("Delete", primitiveId) is { } refusal)
        {
            return ShapeWriteOutcome.Refused(refusal);
        }

        // The load-bearing R4.8 assertion. Deleting is authorised by the ownership
        // tag, not by the name, so a user's shape that happens to share an
        // identifier is refused NotFound and never removed. A fake that keyed only
        // on _owned would let a reconciler delete user content and stay green.
        if (!CarriesOwnTag(primitiveId))
        {
            return ShapeWriteOutcome.Refused(ShapeWriteRefusal.NotFound);
        }

        _owned.Remove(primitiveId);
        _shapes.Remove(primitiveId);
        return ShapeWriteOutcome.Ok();
    }

    /// <summary>
    /// Every duplicate-delete attempt, with the positional proof and the outcome.
    /// </summary>
    public List<(int CollectionIndex, int SurvivorCollectionIndex, string SurvivorName, ShapeWriteRefusal? Refusal)> DuplicateAttempts { get; } = [];

    /// <summary>The duplicate names the fake deleted, in order.</summary>
    public List<string> DuplicateDeletes { get; } = [];

    /// <summary>The duplicate names the fake refused, in order.</summary>
    public List<string> DuplicateRefusals { get; } = [];

    /// <summary>
    /// Models the narrowly scoped duplicate delete positionally: the caller's survivor link,
    /// the index order, and both live tag reads must hold, or nothing is removed.
    /// </summary>
    /// <param name="collectionIndex">The duplicate's 1-based position in the modelled collection.</param>
    /// <param name="survivorCollectionIndex">The survivor's 1-based position.</param>
    /// <param name="survivorName">The proven survivor's name.</param>
    /// <param name="expectedTag">The survivor's tag, as the caller proved it.</param>
    /// <returns>The typed result.</returns>
    /// <remarks>
    /// The fake's dictionary preserves insertion order and refuses a duplicate name, so its
    /// 1-based enumeration is a faithful positional model for the tests that use it (none of
    /// which seeds two same-named shapes; the real host is modelled by
    /// <c>ExcelShapeWriterDuplicateTests</c>).
    /// </remarks>
    public ShapeWriteOutcome DeleteDuplicateOwnedShape(
        int collectionIndex,
        int survivorCollectionIndex,
        string survivorName,
        string expectedTag)
    {
        Calls.Add("DeleteDuplicateOwnedShape:" + collectionIndex.ToString(CultureInfo.InvariantCulture));

        if (RefusalFor("DeleteDuplicateOwnedShape", collectionIndex.ToString(CultureInfo.InvariantCulture)) is { } injected)
        {
            DuplicateAttempts.Add((collectionIndex, survivorCollectionIndex, survivorName, injected));
            DuplicateRefusals.Add(collectionIndex.ToString(CultureInfo.InvariantCulture));
            return ShapeWriteOutcome.Refused(injected);
        }

        List<string> names = [.. _shapes.Keys];
        string? duplicateName = collectionIndex >= 1 && collectionIndex <= names.Count
            ? names[collectionIndex - 1]
            : null;
        string? survivorNameAt = survivorCollectionIndex >= 1 && survivorCollectionIndex <= names.Count
            ? names[survivorCollectionIndex - 1]
            : null;
        bool proven =
            collectionIndex > survivorCollectionIndex
            && string.Equals(
                ShapeOwnershipTag.ForPrimitiveId(survivorName),
                expectedTag,
                StringComparison.Ordinal)
            && survivorNameAt is not null
            && string.Equals(_shapes[survivorNameAt].AlternativeText, expectedTag, StringComparison.Ordinal)
            && duplicateName is not null
            && string.Equals(_shapes[duplicateName].AlternativeText, expectedTag, StringComparison.Ordinal);
        if (!proven)
        {
            DuplicateAttempts.Add((collectionIndex, survivorCollectionIndex, survivorName, ShapeWriteRefusal.NotFound));
            DuplicateRefusals.Add(collectionIndex.ToString(CultureInfo.InvariantCulture));
            return ShapeWriteOutcome.Refused(ShapeWriteRefusal.NotFound);
        }

        _ = _shapes.Remove(duplicateName!);
        _ = _owned.Remove(duplicateName!);
        DuplicateAttempts.Add((collectionIndex, survivorCollectionIndex, survivorName, null));
        DuplicateDeletes.Add(duplicateName!);
        return ShapeWriteOutcome.Ok();
    }

    /// <summary>How many shape-write batches the caller opened.</summary>
    public int BatchesStarted { get; private set; }

    /// <summary>How many of those batches were disposed.</summary>
    /// <remarks>
    /// Paired with <see cref="BatchesStarted"/> this is how a test proves the reconcile
    /// disposes its batch on every exit path — including the refusal path that returns
    /// early from the middle of a plan. A leaked batch is not observable through
    /// <see cref="Calls"/>, so without this counter the guarantee would be untestable.
    /// </remarks>
    public int BatchesDisposed { get; private set; }

    private int _batchDepth;

    /// <summary>
    /// Opens the adapter's batch scope. The fake models the real contract: batches do not
    /// nest, and a scope disposes exactly once.
    /// </summary>
    /// <returns>The scope that ends the batch.</returns>
    public IDisposable BeginBatch()
    {
        if (_batchDepth > 0)
        {
            throw new InvalidOperationException("A shape-write batch is already open. Batches do not nest.");
        }

        BatchesStarted++;
        _batchDepth++;
        return new BatchScope(this);
    }

    private sealed class BatchScope(FakeShapeWritePort owner) : IDisposable
    {
        private bool _disposed;

        public void Dispose()
        {
            if (_disposed)
            {
                throw new InvalidOperationException("A shape-write batch was disposed twice.");
            }

            _disposed = true;
            owner.BatchesDisposed++;
            owner._batchDepth--;
        }
    }

    /// <summary>
    /// Whether the shape the host holds under this name carries the ownership tag
    /// for that same identifier — the fake's model of the adapter's
    /// <c>CarriesOwnershipTagFor</c>.
    /// </summary>
    /// <param name="primitiveId">The identifier the caller is acting on.</param>
    /// <returns><see langword="true"/> only on an exact tag match.</returns>
    private bool CarriesOwnTag(string primitiveId) =>
        _shapes.TryGetValue(primitiveId, out FakeShape? shape)
        && shape.Owned
        && string.Equals(
            shape.AlternativeText,
            ShapeOwnershipTag.ForPrimitiveId(primitiveId),
            StringComparison.Ordinal);

    public IReadOnlyList<string> ListOwned()
    {
        ListOwnedCallCount++;
        Calls.Add("ListOwned");
        return [.. _owned];
    }

    /// <summary>How many owned shapes the last <see cref="LockOwnedShapes"/> call locked.</summary>
    public int LockedShapeCount { get; private set; }

    /// <summary>How many times <see cref="LockOwnedShapes"/> was called.</summary>
    public int LockOwnedShapesCallCount { get; private set; }

    /// <inheritdoc />
    public ShapeWriteOutcome LockOwnedShapes()
    {
        LockOwnedShapesCallCount++;
        Calls.Add("LockOwnedShapes");
        if (Refusals.TryGetValue("LockOwnedShapes", out ShapeWriteRefusal? refusal) && refusal is { } reason)
        {
            return ShapeWriteOutcome.Refused(reason);
        }

        LockedShapeCount = _owned.Count;
        return ShapeWriteOutcome.Ok();
    }

    /// <summary>The identifiers this fake was asked to unlock, in order.</summary>
    public List<string> Unlocked { get; } = [];

    /// <inheritdoc />
    public ShapeWriteOutcome UnlockShape(string primitiveId)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(primitiveId);
        Calls.Add("UnlockShape:" + primitiveId);
        if (Refusals.TryGetValue("UnlockShape", out ShapeWriteRefusal? refusal) && refusal is { } reason)
        {
            return ShapeWriteOutcome.Refused(reason);
        }

        if (!_shapes.ContainsKey(primitiveId) || !_owned.Contains(primitiveId))
        {
            return ShapeWriteOutcome.Refused(ShapeWriteRefusal.NotFound);
        }

        Unlocked.Add(primitiveId);
        return ShapeWriteOutcome.Ok();
    }

    /// <summary>
    /// Identifiers whose live geometry has drifted from the last write — the model of a
    /// host that moved or resized a shape on its own (a row insert, a hidden row, a user
    /// drag).
    /// </summary>
    /// <remarks>
    /// Empty by default, so an unchanged fake host verifies as matching and the
    /// existing "scheduled refresh skips unchanged shapes" pins keep their meaning. A
    /// test seeds an identifier here to prove the reconciler rewrites it despite an
    /// identical payload signature.
    /// </remarks>
    public HashSet<string> DriftedGeometry { get; } = new(StringComparer.Ordinal);

    /// <summary>How many times the reconciler asked the host to verify a shape.</summary>
    public int GeometryMatchChecks { get; private set; }

    public bool GeometryMatches(OfficeShapeRequest request)
    {
        GeometryMatchChecks++;
        return _owned.Contains(request.PrimitiveId)
            && !DriftedGeometry.Contains(request.PrimitiveId);
    }

    public ShapeWriteOutcome ApplyZOrder(IReadOnlyList<string> backToFront)
    {
        Calls.Add("ZOrder");
        if (backToFront.Count == 0)
        {
            return ShapeWriteOutcome.Ok();
        }

        // R4.8: the z-order pass is a mutation path like any other, so it is
        // authorised by the ownership tag and not by the name. The real adapter
        // proves ownership for every named shape in a preflight and refuses the whole
        // pass rather than applying a partial order; without the same check here, a
        // sentinel could be reordered by a refresh and this fake would report success
        // — a preservation guarantee that silently did not hold on one path.
        foreach (var primitiveId in backToFront)
        {
            if (!CarriesOwnTag(primitiveId))
            {
                return ShapeWriteOutcome.Refused(ShapeWriteRefusal.NotFound);
            }
        }

        ZOrderLists.Add(backToFront);
        return Refusals.TryGetValue("ZOrder", out ShapeWriteRefusal? refusal) && refusal is { } reason
            ? ShapeWriteOutcome.Refused(reason)
            : ShapeWriteOutcome.Ok();
    }

    /// <summary>
    /// Resolves a configured refusal, either by identifier
    /// (<c>"Update:row-2:bar"</c>) or by call ordinal
    /// (<c>"Update#3"</c>), or returns <see langword="null"/> for none.
    /// </summary>
    private ShapeWriteRefusal? RefusalFor(string method, string primitiveId)
    {
        if (Refusals.TryGetValue(method + ":" + primitiveId, out ShapeWriteRefusal? byName))
        {
            return byName;
        }

        int ordinal = Calls.Count(call => call.StartsWith(method, StringComparison.Ordinal));
        return Refusals.TryGetValue(method + "#" + ordinal, out ShapeWriteRefusal? byOrdinal)
            ? byOrdinal
            : null;
    }
}
