using GanttCreator.Core;
using GanttCreator.Core.Scene;

namespace GanttCreator.Office;

/// <summary>
/// One shape write requested by the live renderer: create, update, or delete
/// one owned shape by its stable scene identifier.
/// </summary>
/// <param name="PrimitiveId">
/// The stable role-derived scene primitive identifier. It becomes the shape's
/// <c>Name</c> and is the R4.7 reconciliation key (ADR-0019 D3).
/// </param>
/// <param name="Kind">The Office shape family to create.</param>
/// <param name="Geometry">The point geometry, in scene points.</param>
/// <param name="ZLayer">The scene layer, recorded for R4.5's z-order assertions.</param>
/// <param name="FillColour">The resolved fill colour, or <see langword="null"/> for none.</param>
/// <param name="StrokeColour">The resolved stroke colour, or <see langword="null"/> for none.</param>
/// <param name="LineWidthPt">The resolved outline or line width, or <see langword="null"/>.</param>
/// <param name="FontFamily">The resolved font family for a text shape, or <see langword="null"/>.</param>
/// <param name="FontSizePt">The resolved font size for a text shape, or <see langword="null"/>.</param>
/// <param name="HatchPattern">
/// The resolved hatch pattern, or <see cref="GanttHatchPattern.None"/> for a solid
/// fill. R4.6: the scene's own enum crosses the port so the Core token table and
/// the host mapping cannot drift; the adapter maps it to
/// <c>MsoPatternType</c> and never invents a pattern.
/// </param>
/// <param name="Bold">Whether the resolved typography is bold, or <see langword="null"/>.</param>
/// <param name="Text">The text content for a text shape, or <see langword="null"/>.</param>
/// <param name="Alignment">
/// The resolved horizontal text alignment, or <see langword="null"/> for a
/// shape that carries no text. The scene resolves this (ADR-0018 D4); the
/// adapter only maps it to the host's alignment constant.
/// </param>
/// <param name="StrokeDash">
/// The resolved stroke dash pattern. Solid is the default: a line is
/// continuous unless an approved named style specifies otherwise.
/// </param>
/// <param name="TextColour">
/// The resolved label text colour, or <see langword="null"/> when the scene
/// resolved none. Entity guide §17's delay inside/outside switch is expressed
/// by which value the scene put on the label it emitted, not by anything the
/// adapter decides, so a <see langword="null"/> means "leave the font colour
/// alone" and is never substituted.
/// </param>
/// <param name="HostOwnsExtent">
/// <see langword="true"/> when the host owns this shape's vertical extent
/// (ADR-0052 D6): the shape spans the plot's full height and is placed with
/// <c>xlMoveAndSize</c> so Excel resizes it live on collapse/expand. The
/// default is <see langword="false"/> (scene-owned, <c>xlMove</c>).
/// </param>
/// <param name="LeftInsetPt">
/// The left inset applied inside the text bounds before the text starts, in points. Zero
/// (the default) is the established textbox behaviour. A grouped child's data-panel
/// <c>Description</c> cell carries a positive inset so the copied cell reproduces the
/// worksheet's <c>IndentLevel</c>; the adapter writes it to <c>TextFrame2.MarginLeft</c>.
/// </param>
/// <param name="HatchBackgroundColour">
/// The pattern background colour for a hatched fill (ADR-0077), or null when none. The
/// pattern foreground is <see cref="FillColour"/>.
/// </param>
/// <remarks>
/// Every value is a primitive or a Core-owned type. No interop type crosses
/// this request, so the AddIn compilation never names
/// <c>Microsoft.Office.Interop.Excel</c>.
/// </remarks>
public sealed record OfficeShapeRequest(
    string PrimitiveId,
    OfficeShapeKind Kind,
    OfficeShapeGeometry Geometry,
    ZLayer ZLayer,
    ColourHex? FillColour = null,
    ColourHex? StrokeColour = null,
    double? LineWidthPt = null,
    GanttHatchPattern HatchPattern = GanttHatchPattern.None,
    string? FontFamily = null,
    double? FontSizePt = null,
    bool? Bold = null,
    string? Text = null,
    GanttTextAlignment? Alignment = null,
    ColourHex? TextColour = null,
    GanttStrokeDash StrokeDash = GanttStrokeDash.Solid,
    bool HostOwnsExtent = false,
    double LeftInsetPt = 0,
    ColourHex? HatchBackgroundColour = null);

/// <summary>
/// Narrow port over the live renderer's shape writes: create, update, and
/// delete one owned Excel shape by its stable scene identifier, and report
/// which owned shapes currently exist.
/// </summary>
/// <remarks>
/// <para>
/// The surface is deliberately primitive — no interop type crosses the port —
/// so the AddIn compilation never names <c>Microsoft.Office.Interop.Excel</c>
/// (the CS0433 duplicate-type hazard documented on
/// <see cref="IExcelApplicationAdapter"/>).
/// </para>
/// <para>
/// Every write carries the two ownership members ADR-0019 defines: the shape
/// <c>Name</c> is the full <see cref="OfficeShapeRequest.PrimitiveId"/> and the
/// shape <c>AlternativeText</c> is the bounded
/// <see cref="ShapeOwnershipTag"/> value derived from it. The adapter writes
/// both; the caller never composes either. This is what makes R4.7's
/// reconciliation key and R4.8's preservation filter possible from day one.
/// </para>
/// <para>
/// Reconciliation itself is <em>not</em> this port's job. This port performs
/// single-shape operations by identifier; R4.7 owns the algorithm that
/// compares the scene against <see cref="ListOwned"/> and decides what to
/// update, create, or delete.
/// </para>
/// </remarks>
public interface IShapeWritePort
{
    /// <summary>Creates one owned shape.</summary>
    /// <param name="request">The shape to create.</param>
    /// <returns>The typed result; on a refusal nothing was mutated.</returns>
    ShapeWriteOutcome Create(OfficeShapeRequest request);

    /// <summary>Updates one existing owned shape in place, preserving its name and tag.</summary>
    /// <param name="request">
    /// The shape to update. <see cref="OfficeShapeRequest.PrimitiveId"/> selects
    /// the existing shape; the adapter never renames a shape on update, because
    /// the name is the reconciliation key.
    /// </param>
    /// <returns>
    /// The typed result. A shape that is not found is
    /// <see cref="ShapeWriteRefusal.NotFound"/> rather than a silent success, so
    /// R4.7 can distinguish "already absent" from "updated".
    /// </returns>
    /// <remarks>
    /// <para>
    /// An update re-applies the <strong>geometry of every kind</strong> and, for
    /// a text box, its <strong>content</strong> — the string, the resolved font
    /// tokens, and the resolved alignment. Those are owned generated data, so a
    /// shape that must match a new scene has to be able to say the new thing, not
    /// merely move to the new place.
    /// </para>
    /// <para>
    /// <strong>A refusal here is not a rollback.</strong> The geometry is applied
    /// before the content and the style, and a host that then refuses either write
    /// is reported as <see cref="ShapeWriteRefusal.HostRejected"/> with the shape
    /// <em>already moved</em> and its old content or colour still in place. The
    /// contract is deliberately asymmetric with <see cref="Create"/>, which
    /// discards a shape it could not finish: a shape that was found rather than
    /// created belongs to a previous render, and deleting and recreating it to
    /// undo a refusal would discard the user's work the moment the host was briefly
    /// busy. The shape stays on the sheet under its ownership tag, so the next
    /// reconcile reaches it again. Callers must therefore treat a refusal as "this
    /// shape is not yet correct", not as "nothing happened", and must not roll
    /// forward past one.
    /// </para>
    /// <para>
    /// A scene value with no host mapping is <em>not</em> a refusal and is not
    /// caught: it raises <see cref="ArgumentOutOfRangeException"/> from the
    /// adapter, because it is a drift defect between the entity guide and the
    /// mapping rather than a host failure.
    /// </para>
    /// <para>
    /// Two members are deliberately NOT rewritten. <see cref="OfficeShapeRequest.PrimitiveId"/>
    /// is the reconciliation key this method's caller matched on, and the
    /// alternative-text ownership tag (ADR-0019) is the ownership proof;
    /// re-stamping either would silently "repair" a shape a user edited, which
    /// is R9.4's job to report.
    /// </para>
    /// <para>
    /// That same reasoning is why the update is <strong>authorised by the
    /// ownership tag, not by the name</strong>, exactly as
    /// <see cref="Delete"/> is: a shape whose alternative text does not carry a
    /// valid <see cref="ShapeOwnershipTag"/> is refused as
    /// <see cref="ShapeWriteRefusal.NotFound"/> and never touched, so a refresh cannot
    /// move or rewrite a user's shape that happens to share an identifier (R4.8).
    /// </para>
    /// <para>
    /// <strong>What an update re-applies (corrected 2026-09-28).</strong> An
    /// update re-applies geometry for every kind, a text box's content, and the
    /// full style — fill, stroke, width, and hatch as of R4.6, and the label text
    /// colour as of R4.11. An earlier version of this note said the fill, stroke,
    /// and pattern members were "still create-only because R4.6 owns them" and
    /// that a refresh changing only a colour would leave the old colour behind.
    /// That was true when written and is now false; R4.6 landed in
    /// <c>6520f62</c> and <c>ExcelShapeWriter.Update</c> calls
    /// <c>ApplyStyle</c>. Reconciliation (R4.7) therefore updates a matched shape
    /// in place rather than deleting and recreating it.
    /// </para>
    /// <para>
    /// What an update deliberately does <em>not</em> rewrite is <c>Name</c> and
    /// the ownership tag: the name is the reconciliation key and the tag is the
    /// ownership proof, and re-stamping either would silently "repair" a shape a
    /// user edited, which is R9.4's job to report.
    /// </para>
    /// </remarks>
    ShapeWriteOutcome Update(OfficeShapeRequest request);

    /// <summary>
    /// Moves or resizes one existing owned shape to the request's geometry, WITHOUT
    /// re-applying its content, style or typography.
    /// </summary>
    /// <param name="request">The scene's desired shape; only its kind and box are applied.</param>
    /// <returns>The same typed result <see cref="Update"/> returns.</returns>
    /// <remarks>
    /// <para>
    /// <b>When this is correct.</b> When the shape's content and appearance are provably
    /// unchanged — the reconciliation knows this from the payload cache's per-part hashes,
    /// and a kind change is never routed here — so the only thing that can differ is where
    /// the shape sits. A row relocation, a row-height change, or a date edit that keeps the
    /// plot scale are exactly that case, and they are the common ones: a full update costs
    /// ~15–18 ms per primitive on the live host, while the four geometry writes cost ~0.5 ms.
    /// </para>
    /// <para>
    /// <b>What it deliberately does not do.</b> It does not repair a fill, stroke, font or
    /// text a user changed by hand. The explicit Refresh re-applies everything, so a
    /// hand-edited shape converges there; an automatic refresh converges the geometry and
    /// leaves the user's own formatting alone (ADR-0053).
    /// </para>
    /// <para>
    /// The authorisation rule is unchanged: the ownership tag, not the name, authorises the
    /// write, and an absent or unowned shape is <see cref="ShapeWriteRefusal.NotFound"/>.
    /// </para>
    /// </remarks>
    ShapeWriteOutcome UpdateGeometry(OfficeShapeRequest request);

    /// <summary>
    /// Re-applies one existing owned shape's geometry, placement, and text content, without
    /// repeating the appearance or typography the grouped appearance pass already wrote.
    /// </summary>
    /// <param name="request">The shape to update.</param>
    /// <returns>The typed result; a missing or unowned shape is <see cref="ShapeWriteRefusal.NotFound"/>.</returns>
    /// <remarks>
    /// The per-shape half of the grouped update: the box and the string are unique to each
    /// shape, while the fill, stroke, and text formatting are shared by every shape with the
    /// same appearance. <see cref="ApplyGroupAppearance"/> writes the shared half once; this
    /// method writes the unique half. It must never be used without a successful group pass
    /// for the same request, or the shape's style would be left stale.
    /// <para>
    /// A caller that has read <see cref="ShapeGroupWriteOutcome.Mismatched"/> must dispatch
    /// this method only for an identifier the group pass reported, and only when that list is
    /// not <see langword="null"/>. The group pass already compared the box, placement and
    /// string for every member, so a converged shape needs no second read or write.
    /// </para>
    /// </remarks>
    ShapeWriteOutcome UpdateContent(OfficeShapeRequest request);

    /// <summary>
    /// Writes the shared appearance and typography of a set of update requests, once per
    /// identical appearance group.
    /// </summary>
    /// <param name="requests">The appearance-changing updates from one reconciliation.</param>
    /// <returns>The typed group result; on a refusal no group after the failing one was written.</returns>
    /// <remarks>
    /// <para>
    /// The requests are bucketed into two independent families, because the two writes touch
    /// disjoint members: a <c>Fill</c>/<c>Line</c> write cannot change <c>TextFrame2</c>, and
    /// a <c>TextFrame2</c> write cannot change the fill or stroke. The style bucket is keyed by
    /// kind, the host-owned extent, fill, stroke, line width, hatch, dash, and a line's
    /// direction; the typography bucket is keyed by font family/size/weight, alignment, text
    /// colour, and the left inset. A text box that differs only in fill therefore shares its
    /// typography range, and one that differs only in text colour shares its style range.
    /// Each bucket is written through one <c>ShapeRange</c> where it has more than one shape,
    /// and through the single shape otherwise. Every shape is resolved and ownership-proven
    /// before the first write, so a missing or user-edited shape refuses the pass rather than
    /// styling the rest of it.
    /// </para>
    /// <para>
    /// This method does not write text content or geometry, but it does VERIFY both while it
    /// preflights the range, and it returns the identifiers that still differ in
    /// <see cref="ShapeGroupWriteOutcome.Mismatched"/>. The caller follows the pass with
    /// <see cref="UpdateContent"/> for those identifiers only, so a converged shape pays the
    /// verification reads once instead of a tag read, a re-resolution and a no-op write. A
    /// port that does not verify returns <see langword="null"/> and the caller keeps the older
    /// behaviour of visiting every request.
    /// </para>
    /// <para>
    /// Before writing a bucket, every member of every shape in it is compared with the live
    /// value; a bucket whose shapes all match is read and not written. Reads are 3-10 times
    /// cheaper than writes, so a converged pass trades the style block for verification
    /// reads (ADR-0054 amendment 2026-11-20).
    /// </para>
    /// </remarks>
    ShapeGroupWriteOutcome ApplyGroupAppearance(IReadOnlyList<OfficeShapeRequest> requests);

    /// <summary>
    /// Locks every shape this add-in owns, so the user cannot drag or delete it (ADR-0055).
    /// </summary>
    /// <returns>The same typed result the other write operations return.</returns>
    /// <remarks>
    /// <para>
    /// A create stamps <c>Locked</c> already; this is the one-time back-fill for shapes created
    /// before the rule existed. It is deliberately a separate operation rather than something
    /// <see cref="ListOwned"/> does, because <see cref="ListOwned"/> runs on every refresh and
    /// ADR-0055 forbids adding a step there: reading <c>Locked</c> once per shape per pass would
    /// cost more than the write it avoids. This runs when protection is armed — once per
    /// workbook — and when the CHART toggle is switched back on.
    /// </para>
    /// <para>
    /// Ownership is proved by the tag, exactly as <see cref="Delete"/> and <see cref="Update"/>
    /// prove it, so a user's shape that happens to share a name is never locked. The write is
    /// conditional: a shape already locked is read and left alone.
    /// </para>
    /// </remarks>
    ShapeWriteOutcome LockOwnedShapes();

    /// <summary>
    /// Clears <c>Locked</c> on ONE owned shape, so the user can drag it deliberately (ADR-0055).
    /// </summary>
    /// <param name="primitiveId">The scene primitive id, which is also the shape's name.</param>
    /// <returns>The typed result; <see cref="ShapeWriteRefusal.NotFound"/> for an absent or unowned shape.</returns>
    /// <remarks>
    /// <para>
    /// Ownership is proved by the tag, exactly as every other operation proves it, so a user's shape
    /// that shares a name is refused rather than unlocked — the command must not hand the user a
    /// writable chart element the add-in does not own.
    /// </para>
    /// <para>
    /// Clearing <c>Locked</c> is inert while the sheet is protected, so the caller must release the
    /// protection as well; the two together are what makes a shape draggable. The CHART toggle records
    /// the release in <see cref="ProtectionPreferences"/>, which is what keeps the automatic refresh
    /// out of the way until the toggle is switched back on or the user asks for an explicit Refresh.
    /// </para>
    /// </remarks>
    ShapeWriteOutcome UnlockShape(string primitiveId);

    /// <summary>
    /// Begins a reconciliation batch, in which the target worksheet and the protection
    /// guard are resolved ONCE for every operation until the returned scope is disposed.
    /// </summary>
    /// <returns>The batch scope; disposing it ends the batch.</returns>
    /// <remarks>
    /// <para>
    /// <b>Why.</b> Resolving the target walks <c>Sheets</c> and <c>ListObjects</c> and queries
    /// the protection guard -- about six round trips, two of them collection walks, on the
    /// expensive side of this port's cost model. That work was repeated for every create,
    /// update, geometry move, delete, geometry check and z-order preflight, so a 42-primitive
    /// relocation paid it 42 times for a target that cannot change while the batch runs
    /// (ADR-0020 disables events for the whole refresh).
    /// </para>
    /// <para>
    /// <b>What a batch does NOT change.</b> Each operation still validates its request, still
    /// authorises itself against the shape's ownership tag, and still resolves the shape by
    /// name -- a name can appear or disappear inside a batch when a create or delete runs.
    /// Only the target and the guard are hoisted, and the guard's per-target check still runs
    /// once (R4.8 D3), just not once per shape.
    /// </para>
    /// <para>
    /// Batches do not nest. A caller that opens one twice is a defect and is refused rather
    /// than silently sharing state.
    /// </para>
    /// </remarks>
    IDisposable BeginBatch();

    /// <summary>
    /// Reports whether the live shape already matches the request's GEOMETRY and
    /// PLACEMENT, so a payload-equality skip can be verified against the host instead of
    /// trusted.
    /// </summary>
    /// <param name="request">The scene's desired shape.</param>
    /// <returns>
    /// <see langword="true"/> when the owned shape for the identifier carries the
    /// request's bounding box and the placement the request's class requires
    /// (<c>xlMove</c> for a scene-owned shape, <c>xlMoveAndSize</c> for a host-owned
    /// one, ADR-0052 D6–D8); <see langword="false"/> for an absent, unowned, moved,
    /// resized, or wrongly-placed shape.
    /// </returns>
    /// <remarks>
    /// <para>
    /// <b>Why geometry can be verified when text and style cannot.</b> R4.7 D5 rejected
    /// a full property diff because a <see langword="null"/> text colour or font means
    /// "leave the host alone", so intent is unobservable after a write. Geometry has no
    /// such member: the scene states four absolute numbers, so comparing the host's four
    /// numbers to them cannot be ambiguous. Without this check the delta cache's
    /// payload signature proves what the SCENE wanted, not what the HOST holds — and the
    /// host moves and resizes <c>xlMoveAndSize</c> shapes whenever rows are inserted,
    /// hidden, shown, or re-heighted.
    /// </para>
    /// <para>
    /// For a host-owned shape the height comparison uses
    /// <see cref="HostOwnedGeometry.HostResizeTolerancePt"/>
    /// rather than the strict geometry tolerance, because Excel resizes
    /// <c>xlMoveAndSize</c> shapes proportionally and repeated collapse/expand cycles
    /// can drift by a fraction of a point (ADR-0052 D8).
    /// </para>
    /// <para>
    /// Cheap by design: one indexed name lookup and five property reads per unchanged
    /// shape, against a full update that costs one or more writes per shape.
    /// </para>
    /// </remarks>
    bool GeometryMatches(OfficeShapeRequest request);

    /// <summary>Deletes one owned shape by its scene identifier.</summary>
    /// <param name="primitiveId">The stable scene primitive identifier.</param>
    /// <returns>
    /// The typed result. A shape that is not found is
    /// <see cref="ShapeWriteRefusal.NotFound"/> rather than a silent success, so
    /// R4.7 can distinguish "already absent" from "deleted".
    /// </returns>
    ShapeWriteOutcome Delete(string primitiveId);

    /// <summary>
    /// Deletes one strictly proven duplicate copy of an owned shape (R9.4, Option C,
    /// positional identity).
    /// </summary>
    /// <param name="collectionIndex">
    /// The duplicate's 1-based host collection index — the position <c>Shapes.Item(index)</c>
    /// resolves. The live host preserves a custom name through copy/paste, so an index, not a
    /// name, is the only unambiguous identity for the shape to delete.
    /// </param>
    /// <param name="survivorCollectionIndex">
    /// The survivor's 1-based host collection index. It must be lower than
    /// <paramref name="collectionIndex"/>; the lower-index shape is retained.
    /// </param>
    /// <param name="survivorName">
    /// The name of the survivor the classifier retained. It is used only for the caller-drift
    /// tag recomputation, never to resolve a shape.
    /// </param>
    /// <param name="expectedTag">The survivor's ownership tag, as the caller proved it.</param>
    /// <returns>
    /// The typed result. <see cref="ShapeWriteRefusal.NotFound"/> when the supplied tag is not
    /// the survivor's tag, when either index is out of range, when the duplicate's index is not
    /// greater than the survivor's, when either live shape no longer carries
    /// <paramref name="expectedTag"/>, or when the duplicate is absent; on a refusal nothing is
    /// deleted.
    /// </returns>
    /// <remarks>
    /// <para>
    /// <see cref="Delete"/> cannot serve here: it resolves <c>NameFor(primitiveId)</c> and
    /// requires that name's own tag. On the live host a pasted copy keeps the original custom
    /// name, so name resolution would return the survivor and delete the wrong shape. This member
    /// is the narrow exception the owner authorised: it never renames, re-tags, or moves anything,
    /// it resolves both shapes by collection index only, and it deletes only when the caller's
    /// survivor link (the recomputed tag equals <paramref name="expectedTag"/>), the index order,
    /// and the live tag reads on both shapes hold.
    /// </para>
    /// <para>
    /// The live survivor read is what makes the delete geometry-safe: while the lower-index shape
    /// still carries the tag, deleting a higher-index shape with the same tag cannot remove the
    /// scene entity or move it.
    /// </para>
    /// <para>
    /// The staging scheme is unaffected: a staging writer refuses this member as
    /// <see cref="ShapeWriteRefusal.NotFound"/>, because staging names carry the staging prefix
    /// and a staged shape can never be a live duplicate.
    /// </para>
    /// </remarks>
    ShapeWriteOutcome DeleteDuplicateOwnedShape(
        int collectionIndex,
        int survivorCollectionIndex,
        string survivorName,
        string expectedTag);

    /// <summary>Lists the scene identifiers of every owned shape on the Gantt worksheet.</summary>
    /// <returns>
    /// The owned scene identifiers in ordinal order. A shape is owned only when
    /// its alternative text carries a valid <see cref="ShapeOwnershipTag"/>; an
    /// unowned or malformed shape is excluded, never repaired here.
    /// </returns>
    IReadOnlyList<string> ListOwned();

    /// <summary>Applies z-order by moving shapes within the worksheet's z-order.</summary>
    /// <param name="backToFront">
    /// The scene identifiers in the exact back-to-front order the scene declares,
    /// lowest <see cref="ZLayer"/> first.
    /// </param>
    /// <returns>The typed result; on a refusal nothing was mutated.</returns>
    /// <remarks>
    /// <para>
    /// The host exposes <c>ZOrder(MsoZOrderCmd)</c> as a relative command and
    /// <c>ZOrderPosition</c> as a read-only observation, so the order is applied in one
    /// deterministic pass that sends each shape to the back <strong>in reverse list
    /// order</strong>. <c>msoSendToBack</c> is absolute, so walking the scene's
    /// back-to-front list from the front end leaves the final order equal to the scene's
    /// whatever the host's prior order was; forward order would produce its exact
    /// reverse. This is the single pass R4.5 D2 requires: no per-shape
    /// <c>BringToFront</c>, and no z-order call outside this method.
    /// </para>
    /// <para>
    /// <strong>Preflight, then commit.</strong> Every identifier is resolved and proved
    /// owned <em>before</em> the first command is issued. A shape that is absent, or that
    /// is present but does not carry the ownership tag for its identifier, refuses the
    /// <strong>entire list</strong> as <see cref="ShapeWriteRefusal.NotFound"/> with zero
    /// <c>ZOrder</c> calls — the same reason <see cref="Update"/> and
    /// <see cref="Delete"/> report, and deliberately indistinguishable from an absent
    /// shape, because re-stamping an unowned shape's tag would silently "repair" a
    /// user-drawn shape that is R9.4's job to report. Ownership is checked in the same
    /// preflight as existence so that an unowned shape late in the list cannot leave the
    /// earlier shapes already moved.
    /// </para>
    /// </remarks>
    ShapeWriteOutcome ApplyZOrder(IReadOnlyList<string> backToFront);
}
