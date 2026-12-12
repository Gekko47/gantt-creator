namespace GanttCreator.Core;

/// <summary>Cross-row validation pass for <see cref="GanttRowValidator"/>.</summary>
internal static class GanttRowCrossRowValidator
{
    internal static void CheckCriticalParents(
        IReadOnlyList<GanttRowDto> rows,
        ValidatedRow?[] perRow,
        Dictionary<string, int> canonicalById,
        HashSet<string> duplicateIds,
        List<GanttValidationIssue> issues
    )
    {
        HashSet<int> cycleRows = CheckParentCycles(rows, perRow, canonicalById, duplicateIds, issues);

        // Resolve each Critical Interval ParentId against the same batch.
        for (int i = 0; i < rows.Count; i++)
        {
            ValidatedRow? parsed = perRow[i];
            if (parsed is null
                || !EntityHierarchyCatalog.MayBeChild(parsed.Type ?? GanttEntityType.Spacer)
                || parsed.Event?.ParentId is null)
            {
                continue;
            }

            if (cycleRows.Contains(i))
            {
                continue;
            }

            string key = parsed.Event.ParentId.Value;
            if (duplicateIds.Contains(key))
            {
                issues.Add(
                    new GanttValidationIssue(
                        rows[i].RowNumber,
                        "ParentId",
                        GanttValidationCodes.ParentAmbiguous,
                        GanttValidationSeverity.Error,
                        $"ParentId '{key}' is ambiguous because multiple rows carry that Id."
                    )
                );
                perRow[i] = parsed with { HasBlockingError = true };
                continue;
            }

            if (!canonicalById.TryGetValue(key, out int parentIndex))
            {
                issues.Add(
                    new GanttValidationIssue(
                        rows[i].RowNumber,
                        "ParentId",
                        GanttValidationCodes.ParentUnknown,
                        GanttValidationSeverity.Error,
                        $"ParentId '{key}' does not match any Id in the table."
                    )
                );
                perRow[i] = parsed with { HasBlockingError = true };
                continue;
            }

            ValidatedRow? parent = perRow[parentIndex];
            if (parent is not { Event: not null, HasBlockingError: false })
            {
                issues.Add(
                    new GanttValidationIssue(
                        rows[i].RowNumber,
                        "ParentId",
                        GanttValidationCodes.ParentInvalid,
                        GanttValidationSeverity.Error,
                        $"ParentId '{key}' references a row that did not validate as a usable event."
                    )
                );
                perRow[i] = parsed with { HasBlockingError = true };
                continue;
            }

            // R4.7A D9: a parent must be able to OWN children per the matrix, not
            // merely be a Span. R5.3 D1: only activities, procurement, delay
            // events and custom activities own; milestones are leaves,
            // CriticalInterval and Delineator are child-only, Splitter/Spacer
            // are standalone. The matrix is the single authority; this check
            // simply consults it.
            if (!EntityHierarchyCatalog.MayOwnChildren(parent.Type!.Value))
            {
                issues.Add(
                    new GanttValidationIssue(
                        rows[i].RowNumber,
                        "ParentId",
                        GanttValidationCodes.ParentNotSpan,
                        GanttValidationSeverity.Error,
                        $"ParentId '{key}' must reference a type that may own children."
                    )
                );
                perRow[i] = parsed with { HasBlockingError = true };
            }
        }

        // R5.3 D1: CriticalInterval and Delineator never own, so they can never
        // be the parent in a resolved hierarchy. The loop above therefore
        // decides a child against a parent that has not been decided yet, so
        // the same rows in the opposite order would block the child.
        // Propagate each newly blocked parent to its dependents
        // until no further row changes, which makes the outcome independent of
        // the input order.
        PropagateBlockedParents(rows, perRow, canonicalById, duplicateIds, issues);
    }

    /// <summary>
    /// Blocks every still-undecided child row whose canonical parent row is already
    /// blocked, repeating until no further row is blocked so a chain of dependent
    /// children is covered.
    /// </summary>
    /// <param name="rows">The neutral body rows in table order.</param>
    /// <param name="perRow">The per-row state to update.</param>
    /// <param name="canonicalById">First-canonical row index by Id text.</param>
    /// <param name="duplicateIds">Ids carried by more than one row.</param>
    /// <param name="issues">The row issue sink.</param>
    /// <remarks>
    /// <para>
    /// <b>Every child-capable type, not only Critical Interval.</b> The predicate is
    /// <see cref="EntityHierarchyCatalog.MayBeChild"/> -- the single matrix -- so a
    /// child activity, child milestone or critical milestone is propagated exactly as
    /// a critical interval is. Keying on <c>Type == CriticalInterval</c> meant a child
    /// whose parent had just been refused for an unrelated reason (a bad date, a style
    /// key that does not resolve) survived as a valid event pointing at a parent that
    /// was not in <c>Events</c> at all, and the chart then had to resolve that edge
    /// itself. The matrix is the same authority the direct parent pass consults, so
    /// the two cannot disagree about who is a child.
    /// </para>
    /// <para>
    /// <b>Order independence.</b> The direct pass decides a child against whatever its
    /// parent row currently looks like, and an authoring surface may place a child
    /// above its parent. This pass is what makes the outcome independent of input
    /// order, and it runs again after <see cref="CheckChildCapacityAndDepth"/> so a
    /// parent that only becomes blocked THERE -- over the seven-child cap, or the depth
    /// rule -- propagates to its own children in the same validation.
    /// </para>
    /// </remarks>
    internal static void PropagateBlockedParents(
        IReadOnlyList<GanttRowDto> rows,
        ValidatedRow?[] perRow,
        Dictionary<string, int> canonicalById,
        HashSet<string> duplicateIds,
        List<GanttValidationIssue> issues
    )
    {
        // Rows that already carry a blocking error were decided by the field
        // pass, the cycle pass, or the direct parent pass; re-reporting them
        // here would duplicate that finding.
        HashSet<int> decided = [];
        for (int i = 0; i < rows.Count; i++)
        {
            if (perRow[i] is { HasBlockingError: true }
                && EntityHierarchyCatalog.MayBeChild(perRow[i]!.Type ?? GanttEntityType.Spacer))
            {
                _ = decided.Add(i);
            }
        }

        bool changed = true;
        while (changed)
        {
            changed = false;
            for (int i = 0; i < rows.Count; i++)
            {
                if (
                    decided.Contains(i)
                    || perRow[i] is not
                    {
                        HasBlockingError: false,
                        Event.ParentId: { } parentId,
                        Type: { } rowType,
                    }
                    || !EntityHierarchyCatalog.MayBeChild(rowType)
                    || duplicateIds.Contains(parentId.Value)
                    || !canonicalById.TryGetValue(parentId.Value, out int parentIndex)
                    || perRow[parentIndex] is not { HasBlockingError: true }
                )
                {
                    continue;
                }

                issues.Add(
                    new GanttValidationIssue(
                        rows[i].RowNumber,
                        "ParentId",
                        GanttValidationCodes.ParentInvalid,
                        GanttValidationSeverity.Error,
                        $"ParentId '{parentId.Value}' references a row that did not validate as a usable event."
                    )
                );
                perRow[i] = perRow[i]! with { HasBlockingError = true };
                _ = decided.Add(i);
                changed = true;
            }
        }
    }

    /// <summary>
    /// Enforces the two hierarchy limits the product fixes: at most
    /// <see cref="EntityHierarchyCatalog.MaxChildrenPerParent"/> children per
    /// parent, and at most <see cref="EntityHierarchyCatalog.MaxDepth"/> levels of
    /// nesting.
    /// </summary>
    /// <remarks>
    /// <para>
    /// This runs after <c>CheckCriticalParents</c> so a row whose parent is
    /// already known to be ambiguous, unknown or invalid is skipped here rather
    /// than counted as a child of a parent that does not exist. A child of a
    /// broken parent is already blocking; adding a second, unrelated error would
    /// be noise.
    /// </para>
    /// <para>
    /// <b>Determinism.</b> Children are grouped in ascending worksheet row order
    /// and the issue is reported against the parent's row, so the same table
    /// always produces the same findings regardless of enumeration order. Which
    /// children are "the excess" is therefore the ones furthest down the table,
    /// which is also what a user looking at their sheet would expect to be
    /// pointed at.
    /// </para>
    /// </remarks>
    internal static void CheckChildCapacityAndDepth(
        IReadOnlyList<GanttRowDto> rows,
        ValidatedRow?[] perRow,
        Dictionary<string, int> canonicalById,
        HashSet<string> duplicateIds,
        List<GanttValidationIssue> issues
    )
    {
        Dictionary<string, List<int>> childrenByParent = new Dictionary<string, List<int>>(StringComparer.Ordinal);

        for (int i = 0; i < rows.Count; i++)
        {
            ValidatedRow? parsed = perRow[i];
            if (parsed is null
                || parsed.HasBlockingError
                || !EntityHierarchyCatalog.MayBeChild(parsed.Type ?? GanttEntityType.Spacer)
                || parsed.Event?.ParentId is not { } parentId
                || duplicateIds.Contains(parentId.Value)
                || !canonicalById.TryGetValue(parentId.Value, out int parentIndex))
            {
                continue;
            }

            if (!childrenByParent.TryGetValue(parentId.Value, out List<int>? siblings))
            {
                siblings = [];
                childrenByParent[parentId.Value] = siblings;
            }
            siblings.Add(i);

            // Depth: a grandchild is refused -- a child of a child. The rule is
            // uniform in the child's type: a parent that is itself a child puts
            // any child of it at depth 3, whichever type that child is. A
            // Critical Interval used to be exempted here, on the grounds that a
            // critical interval may parent another critical interval while
            // remaining a child of an activity. The owner has ruled that
            // Critical Interval is a level-2 child and cannot itself own a child,
            // so the exemption is withdrawn (R4.7 reconciliation, 2026-09-29) and
            // the depth rule now matches MaxDepth, EntityProjection, and the
            // EntityHierarchyCatalog contract comment, which all already said a
            // critical interval's own parent must be top-level.
            //
            // DEPTH IS DECIDED FROM THE PARENT'S ORIGINAL ParentId, never from the
            // parent's evolving HasBlockingError flag. The flag is order-dependent:
            // in a four-level chain authored top-down, the depth rule blocks row 4
            // while this loop is still running, so row 5 was refused by
            // PropagateBlockedParents as ParentInvalid; authored bottom-up, row 5 is
            // reached first, its parent is not yet blocked, and it was refused as
            // HierarchyTooDeep. The same table produced two different findings for
            // the same row purely from the order rows were supplied in.
            //
            // Whether a row is nested is a fact about the declared hierarchy and is
            // true whatever else is wrong, so it is read from the parent's own
            // ParentId. Classifying a row whose PARENT is blocked stays with
            // PropagateBlockedParents, which reports ParentInvalid; this loop no
            // longer guesses at it, and a parent refused for an unrelated fault (a
            // bad date, an unresolvable StyleKey) still yields exactly one finding
            // on its child, because a TOP-LEVEL parent's ParentId is null and so
            // never trips this rule.
            ValidatedRow? parent = perRow[parentIndex];
            if (parent?.Event?.ParentId is not null)
            {
                issues.Add(
                    new GanttValidationIssue(
                        rows[i].RowNumber,
                        "ParentId",
                        GanttValidationCodes.HierarchyTooDeep,
                        GanttValidationSeverity.Error,
                        $"ParentId '{parentId.Value}' is itself a child, which would nest beyond the supported depth of {EntityHierarchyCatalog.MaxDepth}."
                    )
                );
                parsed = parsed with { HasBlockingError = true };
                perRow[i] = parsed;

                // The row is not counted as a healthy child, so it cannot push a
                // parent over the capacity limit with a child that does not exist
                // in a renderable hierarchy.
                siblings.RemoveAt(siblings.Count - 1);
            }
        }

        foreach ((string? parentId, List<int> children) in childrenByParent.OrderBy(static p => p.Key, StringComparer.Ordinal))
        {
            if (children.Count <= EntityHierarchyCatalog.MaxChildrenPerParent
                || !canonicalById.TryGetValue(parentId, out int parentRowIndex))
            {
                continue;
            }

            issues.Add(
                new GanttValidationIssue(
                    rows[parentRowIndex].RowNumber,
                    "ParentId",
                    GanttValidationCodes.TooManyChildren,
                    GanttValidationSeverity.Error,
                    $"This row has {children.Count} children; at most {EntityHierarchyCatalog.MaxChildrenPerParent} are permitted."
                )
            );
            perRow[parentRowIndex] = perRow[parentRowIndex]! with { HasBlockingError = true };
        }
    }

    /// <summary>
    /// Rejects self-references and longer directed cycles formed by <c>ParentId</c>
    /// values. Ordinary span parents are terminal nodes and are not traversed.
    /// </summary>
    /// <remarks>
    /// An edge whose target Id is duplicated is ambiguous rather than cyclic:
    /// which row the reference means is unknown, so claiming a cycle through it
    /// would replace the accurate <see cref="GanttValidationCodes.ParentAmbiguous"/>
    /// finding. Such an edge terminates the walk instead.
    /// </remarks>
    internal static HashSet<int> CheckParentCycles(
        IReadOnlyList<GanttRowDto> rows,
        ValidatedRow?[] perRow,
        Dictionary<string, int> canonicalById,
        HashSet<string> duplicateIds,
        List<GanttValidationIssue> issues
    )
    {
        HashSet<int> cycleRows = [];
        List<int> path = [];
        Dictionary<int, int> pathIndexByRow = [];

        for (int start = 0; start < rows.Count; start++)
        {
            if (!IsUsableChildCapableRow(start, perRow, canonicalById))
            {
                continue;
            }

            path.Clear();
            pathIndexByRow.Clear();
            int current = start;
            while (current >= 0 && IsUsableChildCapableRow(current, perRow, canonicalById))
            {
                if (pathIndexByRow.TryGetValue(current, out int cycleStart))
                {
                    for (int index = cycleStart; index < path.Count; index++)
                    {
                        _ = cycleRows.Add(path[index]);
                    }

                    break;
                }

                pathIndexByRow[current] = path.Count;
                path.Add(current);
                ValidatedRow? node = perRow[current];
                if (node?.Event?.ParentId is not { } parentId
                    || duplicateIds.Contains(parentId.Value)
                    || !canonicalById.TryGetValue(parentId.Value, out int parentIndex))
                {
                    break;
                }

                current = parentIndex;
            }
        }

        foreach (int rowIndex in cycleRows.OrderBy(index => rows[index].RowNumber))
        {
            issues.Add(
                new GanttValidationIssue(
                    rows[rowIndex].RowNumber,
                    "ParentId",
                    GanttValidationCodes.ParentCycle,
                    GanttValidationSeverity.Error,
                    "ParentId forms a parent cycle: a row names itself or an ancestor as its parent."
                )
            );
            perRow[rowIndex] = perRow[rowIndex]! with { HasBlockingError = true };
        }

        return cycleRows;
    }

    /// <summary>
    /// Returns whether a row is a canonical, error-free, child-capable event that can
    /// participate in the parent graph.
    /// </summary>
    /// <remarks>
    /// <para>
    /// <b>Every child-capable type, not only Critical Interval.</b> The predicate is
    /// <see cref="EntityHierarchyCatalog.MayBeChild"/> — the same single matrix the
    /// direct parent pass and the propagation pass consult, so the three cannot
    /// disagree about who is a child.
    /// </para>
    /// <para>
    /// <b>Why this had to widen.</b> Keying on <c>Type == CriticalInterval</c> meant
    /// a self-reference on a child ACTIVITY was never walked as a cycle. It then
    /// reached the depth rule, whose parent is the row itself and whose
    /// <c>ParentId</c> is non-null, so the user was told the row "is itself a child"
    /// — a depth complaint about a row that is not nested at all. The accurate finding
    /// is that the row names itself, which is what <c>ParentCycle</c> says. A
    /// two-activity cycle behaved the same way: both rows got
    /// <c>HierarchyTooDeep</c> and neither was told the truth.
    /// </para>
    /// </remarks>
    internal static bool IsUsableChildCapableRow(int rowIndex, ValidatedRow?[] perRow, Dictionary<string, int> canonicalById)
    {
        ValidatedRow? row = perRow[rowIndex];
        return row is { Event: not null, HasBlockingError: false, Type: { } rowType }
            && EntityHierarchyCatalog.MayBeChild(rowType)
            && row.Id is not null
            && canonicalById.TryGetValue(row.Id.Value, out int canonicalIndex)
            && canonicalIndex == rowIndex;
    }
}
