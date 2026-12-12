namespace GanttCreator.Core;

/// <summary>
/// Maps neutral <see cref="GanttRowDto"/>s into validated <see cref="GanttEvent"/>s
/// with all-errors reporting. Pure and Office-free: operates only on the DTO
/// values produced by the R2.4 table reader. Never throws for routine bad user
/// input; every row-level fault becomes a <see cref="GanttValidationIssue"/>.
/// Issues sort deterministically by severity, row, field, then code.
/// </summary>
/// <remarks>
/// <para>
/// Rule summary (R2.5 work item): <c>Id</c> required and well-formed with
/// first-canonical duplicate policy; <c>Type</c> must be an exact catalogue
/// display name; dates follow the type's <see cref="EntityDateMode"/>
/// (spans require <c>Start ≤ Finish</c>, point events read <c>Start</c> only);
/// <c>LaneId</c> and <c>StackIndex</c> are optional for every type because they
/// are engine-generated, but a supplied value is still checked (well-formed lane
/// id, non-negative stack) and a value on a type that never reads it is warned
/// rather than silently dropped;
/// <c>ParentId</c> is optional for every child-capable type and a supplied value
/// must name a row in the same batch whose target may own children; a cycle is
/// refused; <c>Custom Activity</c> requires a
/// <c>StyleKey</c> whose existence is deferred to R2.9; label positions and
/// colour overrides are checked against the type's catalogue capabilities
/// (skipped for Custom); <c>Description</c> is optional for every type;
/// <c>SortOrder</c> is blank or an invariant non-negative integer; blank
/// <c>Visible</c> resolves to <see langword="true"/>.
/// </para>
/// </remarks>
public static class GanttRowValidator
{
    /// <summary>
    /// Validates every row and maps rows without blocking errors to events.
    /// </summary>
    /// <param name="rows">The neutral body rows in table order.</param>
    /// <returns>The valid events plus every error and warning in deterministic order.</returns>
    /// <exception cref="ArgumentNullException">Thrown when <paramref name="rows"/> is <see langword="null"/>.</exception>
    public static GanttValidationOutcome Validate(IReadOnlyList<GanttRowDto> rows) =>
        Validate(rows, null);

    /// <summary>
    /// Validates every row using the optional named-style registry. A null
    /// registry preserves the pre-R2.9 validation behaviour.
    /// </summary>
    /// <param name="rows">The neutral body rows in table order.</param>
    /// <param name="styleRegistry">The named-style capabilities, or null for compatibility.</param>
    /// <returns>The valid events plus every error and warning in deterministic order.</returns>
    public static GanttValidationOutcome Validate(
        IReadOnlyList<GanttRowDto> rows,
        GanttStyleRegistry? styleRegistry)
    {
        ArgumentNullException.ThrowIfNull(rows);

        List<GanttValidationIssue> issues = [];
        ValidatedRow?[] perRow = new ValidatedRow?[rows.Count];

        for (int i = 0; i < rows.Count; i++)
        {
            // R5.11 alignment: a semantically empty row is not an entity. It
            // produces no issue and no event, but it still occupies its measured
            // worksheet band, so the chart renders an intentional gap and every
            // later row keeps its own place. The strict form keeps an Excel error
            // value (for example #N/A) as content the user must be told about.
            if (IsSemanticallyEmptyRow.TestStrict(rows[i]))
            {
                perRow[i] = null;
                continue;
            }

            perRow[i] = GanttRowFieldValidator.ValidateFields(rows[i], issues, styleRegistry);
        }

        // Index first-canonical IDs: the first row carrying well-formed text wins,
        // even when that row has other blocking errors. Later rows with the same
        // trimmed text are duplicates.
        Dictionary<string, int> canonicalById = new Dictionary<string, int>(StringComparer.Ordinal);
        HashSet<string> duplicateIds = new HashSet<string>(StringComparer.Ordinal);
        for (int i = 0; i < rows.Count; i++)
        {
            ValidatedRow? parsed = perRow[i];
            if (parsed?.Id is null)
            {
                continue;
            }

            string key = parsed.Id.Value;
            if (!canonicalById.ContainsKey(key))
            {
                canonicalById[key] = i;
            }
            else
            {
                _ = duplicateIds.Add(key);
                issues.Add(
                    new GanttValidationIssue(
                        rows[i].RowNumber,
                        "Id",
                        GanttValidationCodes.DuplicateId,
                        GanttValidationSeverity.Error,
                        $"Duplicate Id '{key}'; the first row carrying it is canonical."
                    )
                );
                perRow[i] = perRow[i]! with { HasBlockingError = true };
            }
        }

        GanttRowCrossRowValidator.CheckCriticalParents(rows, perRow, canonicalById, duplicateIds, issues);
        GanttRowCrossRowValidator.CheckChildCapacityAndDepth(rows, perRow, canonicalById, duplicateIds, issues);

        // Run propagation a second time. A parent can only become blocked in the
        // pass above -- the seven-child cap is reported against the PARENT's row, and
        // the depth rule is what blocks a parent that is itself a child -- and a
        // child of such a parent would otherwise survive as a valid event pointing at
        // a row that is not in `Events`. Without this second pass the outcome also
        // depended on row order for those rows: a child authored above its parent was
        // decided before the parent's blocking finding existed.
        GanttRowCrossRowValidator.PropagateBlockedParents(rows, perRow, canonicalById, duplicateIds, issues);

        List<GanttEvent> events = [];
        for (int i = 0; i < rows.Count; i++)
        {
            ValidatedRow? parsed = perRow[i];
            if (parsed is not null && !parsed.HasBlockingError)
            {
                events.Add(parsed.Event!);
            }
        }

        GanttValidationIssue[] ordered =
        [
            .. issues
                .OrderBy(issue => issue.Severity)
                .ThenBy(issue => issue.RowNumber)
                .ThenBy(issue => issue.Field, StringComparer.Ordinal)
                .ThenBy(issue => issue.Code, StringComparer.Ordinal),
        ];

        return new GanttValidationOutcome(
            Array.AsReadOnly([.. events]),
            Array.AsReadOnly(ordered),
            !ordered.Any(issue => issue.Severity == GanttValidationSeverity.Error)
        );
    }

}
