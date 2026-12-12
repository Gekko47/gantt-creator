using System.Globalization;

namespace GanttCreator.Core;

/// <summary>Per-field validation pass for <see cref="GanttRowValidator"/>.</summary>
internal static class GanttRowFieldValidator
{
    /// <summary>Classifies a raw cell once and records its applicability decision.</summary>
    /// <param name="field">The workbook column name.</param>
    /// <param name="state">The raw cell state.</param>
    /// <param name="relevant">Whether the selected type reads the field.</param>
    /// <param name="add">The row issue sink.</param>
    /// <returns><see langword="true"/> when the field was non-empty and ignored or blocked.</returns>
    internal static bool ClassifyCellState(
        string field,
        GanttCellState state,
        bool relevant,
        Action<string, string, GanttValidationSeverity, string> add
    )
    {
        if (state == GanttCellState.Empty)
        {
            return false;
        }

        if (!relevant)
        {
            add(
                field,
                GanttValidationCodes.NotUsedByType,
                GanttValidationSeverity.Warning,
                $"{field} is not used by this Type and is ignored for geometry."
            );
            return true;
        }

        if (state == GanttCellState.ExcelError)
        {
            add(
                field,
                GanttValidationCodes.CellContainsExcelError,
                GanttValidationSeverity.Error,
                $"{field} contains an Excel error value."
            );
            return true;
        }

        if (state == GanttCellState.Unsupported)
        {
            add(
                field,
                GanttValidationCodes.CellValueUnsupported,
                GanttValidationSeverity.Error,
                $"{field} contains a value unsupported by its column type."
            );
            return true;
        }

        return false;
    }

    internal static ValidatedRow? ValidateFields(
        GanttRowDto row,
        List<GanttValidationIssue> issues,
        GanttStyleRegistry? styleRegistry)
    {
        int rowNumber = row.RowNumber;
        bool hasError = false;

        void Add(string field, string code, GanttValidationSeverity severity, string message)
        {
            issues.Add(new GanttValidationIssue(rowNumber, field, code, severity, message));
            if (severity == GanttValidationSeverity.Error)
            {
                hasError = true;
            }
        }

        bool idBlocked = ClassifyCellState("Id", row.IdCell.State, relevant: true, Add);
        bool typeBlocked = ClassifyCellState("Type", row.TypeCell.State, relevant: true, Add);

        // Id: required, well-formed. Duplicate detection is cross-row.
        GanttRowId? id = null;
        GanttRowId? parsedId = null;
        if (!idBlocked && (!GanttRowId.TryParse(row.Id, out parsedId) || parsedId is null))
        {
            Add(
                "Id",
                GanttValidationCodes.IdMissingOrMalformed,
                GanttValidationSeverity.Error,
                "Id is blank or malformed; expected 'G-' plus 32 lowercase hex digits."
            );
        }
        else if (!idBlocked)
        {
            id = parsedId;
        }

        // Type: required, exact catalogue display name.
        GanttEntityType? type = null;
        EntityTypeDefinition? definition = null;
        GanttEntityType parsedType = default;
        if (!typeBlocked && !EntityTypeCatalog.TryParse(row.TypeText, out parsedType))
        {
            Add(
                "Type",
                GanttValidationCodes.UnknownType,
                GanttValidationSeverity.Error,
                $"Unknown Type '{row.TypeText}'; use one of the {EntityTypeCatalog.Entries.Count} catalogue display names."
            );
        }
        else if (!typeBlocked)
        {
            type = parsedType;
            definition = EntityTypeCatalog.GetDefinition(parsedType);
        }

        // Lane/Stack relevance by kind. Splitter/Spacer are never lane-bound;
        // delineators carry no lane geometry. There is deliberately NO
        // `laneRequired`/`stackRequired` counterpart: both columns are
        // `EngineHidden` (ADR-0029 D8) and R2.8's `GanttRowDefaults` scaffolds
        // them blank, so requiring either one made every Add-Row activity
        // unvalidatable with a blocking error on a cell the user cannot even see.
        // ADR-0012 already made the visible `StackIndex` untrusted and unrequired
        // for layout, and R4.7B derives render-lane ownership in Core
        // (`ProjectionResolver`) rather than reading the `LaneId` cell --
        // `LaneOrdering.LaneKey` already returns a row-scoped key when it is null.
        // A SUPPLIED value is still validated, so this is optional rather than
        // unvalidated.
        bool isSplitterOrSpacer = type is GanttEntityType.Splitter or GanttEntityType.Spacer;
        bool isDelineator = type == GanttEntityType.Delineator;
        bool laneRelevant = !isSplitterOrSpacer && !isDelineator;
        bool startRelevant = definition?.DateMode != EntityDateMode.None;
        bool finishRelevant = definition?.DateMode == EntityDateMode.StartFinish;
        // R4.7A D9: ParentId is authoritative for general hierarchy, not only for
        // Critical Interval, so relevance is driven by the child-capability matrix
        // rather than by a hard-coded `isCriticalInterval`. `definition is not null`
        // is required first, so an unknown Type cannot make ParentId relevant and
        // report a second, misleading error on top of the UnknownType one. Types the
        // matrix does not classify as child-capable -- Splitter, Spacer, Delineator --
        // still fall through to NotUsedByType below, so nothing becomes silently
        // permitted.
        bool parentRelevant = definition is not null && EntityHierarchyCatalog.ParentIdIsRelevant(parsedType);
        // These five columns are read for every Type, so the relevance argument is a
        // literal rather than a flag: the previous always-true locals read as though a
        // rule could make them conditional, and there was none to find.
        bool laneBlocked = ClassifyCellState("LaneId", row.LaneIdCell.State, laneRelevant, Add);
        bool stackBlocked = ClassifyCellState("StackIndex", row.StackIndexCell.State, laneRelevant, Add);
        bool startBlocked = ClassifyCellState("Start", row.StartCell.State, startRelevant, Add);
        bool finishBlocked = ClassifyCellState("Finish", row.FinishCell.State, finishRelevant, Add);
        bool parentBlocked = ClassifyCellState("ParentId", row.ParentIdCell.State, parentRelevant, Add);
        bool styleBlocked = ClassifyCellState("StyleKey", row.StyleKeyCell.State, relevant: true, Add);
        bool labelBlocked = ClassifyCellState("LabelPosition", row.LabelPositionCell.State, relevant: true, Add);
        bool dateLabelBlocked = ClassifyCellState("DateLabelPosition", row.DateLabelPositionCell.State, relevant: true, Add);
        bool fillBlocked = ClassifyCellState("FillColour", row.FillColourCell.State, relevant: true, Add);
        bool strokeBlocked = ClassifyCellState("StrokeColour", row.StrokeColourCell.State, relevant: true, Add);
        _ = ClassifyCellState("Visible", row.VisibleCell.State, relevant: true, Add);
        _ = ClassifyCellState("SortOrder", row.SortOrderCell.State, relevant: true, Add);

        // SiblingOrder (R4.7A D2): engine-maintained, so it is always relevant and
        // is never required. A blank value means "the engine has not assigned one
        // yet" and is reported by the caller, not treated as ordering -- silently
        // reading blank as 0 would make every unassigned row a first child.
        _ = ClassifyCellState("SiblingOrder", row.SiblingOrderCell.State, true, Add);
        if (row.SiblingOrder is { } parsedSiblingOrder)
        {
            if (parsedSiblingOrder < 0)
            {
                Add(
                    "SiblingOrder",
                    GanttValidationCodes.BadSiblingOrder,
                    GanttValidationSeverity.Error,
                    "SiblingOrder must be blank or a non-negative integer."
                );
            }
        }

        GanttRowId? laneId = null;
        if (!laneBlocked)
        {
            if (row.LaneId is null)
            {
                // Blank is the scaffolded and normal state: the column is
                // engine-generated and hidden, and R4.7B derives the render lane in
                // Core. `LaneOrdering.LaneKey` gives a null lane a row-scoped key.
            }
            // No "not used by this Type" arm here. ClassifyCellState already
            // emits it for a non-empty cell on a lane-irrelevant type and
            // reports the field as blocked, so this chain is only entered for a
            // relevant type or an empty cell.
            else if (!GanttRowId.TryParse(row.LaneId, out GanttRowId? laneParsed) || laneParsed is null)
            {
                Add(
                    "LaneId",
                    GanttValidationCodes.LaneIdMissingOrMalformed,
                    GanttValidationSeverity.Error,
                    $"LaneId '{row.LaneId}' is malformed; expected 'G-' plus 32 lowercase hex digits."
                );
            }
            else
            {
                laneId = laneParsed;
            }
        }

        int? stackIndex = null;
        if (!stackBlocked)
        {
            if (row.StackIndex is null)
            {
                // ADR-0012: the visible cell is compatibility data that is neither
                // trusted nor required. `LaneLayoutBuilder` derives the effective
                // stack from row/parent-child position, so a blank cell is correct
                // rather than missing.
            }
            // Same reason as LaneId above: ClassifyCellState owns the
            // "not used by this Type" report and the blocked flag.
            else if (row.StackIndex.Value < 0)
            {
                Add(
                    "StackIndex",
                    GanttValidationCodes.StackIndexNegative,
                    GanttValidationSeverity.Error,
                    "StackIndex must be zero or greater."
                );
            }
            else
            {
                stackIndex = row.StackIndex.Value;
            }
        }

        // Dates by EntityDateMode.
        (DateOnly? start, DateOnly? finish) = ValidateDates(
            row,
            definition,
            startBlocked,
            finishBlocked,
            startRelevant,
            finishRelevant,
            Add);

        GanttRowId? parentId = ValidateParentId(row, parentBlocked, parentRelevant, Add);

        (string? styleKey, GanttStyleDefinition? styleDefinition) = ValidateStyleKey(
            row,
            styleBlocked,
            definition,
            styleRegistry,
            Add);

        GanttLabelPosition? labelPosition = ValidateLabelPosition(
            row,
            labelBlocked,
            type,
            definition,
            styleDefinition,
            Add);

        (GanttDateLabelPosition? dateLabelPosition, GanttLabelPosition? dateLabelPlacement) =
            ValidateDateLabelPosition(row, dateLabelBlocked, type, Add);

        (string? fill, string? stroke) = ValidateColours(
            row,
            fillBlocked,
            strokeBlocked,
            type,
            definition,
            styleDefinition,
            Add);

        int? sortOrder = ValidateSortOrder(row, Add);

        if (id is null || type is null)
        {
            return new ValidatedRow(id, type, definition, null, HasBlockingError: true);
        }

        GanttRowId? laneForEvent = (isSplitterOrSpacer || isDelineator) ? null : laneId;
        int? stackForEvent = (isSplitterOrSpacer || isDelineator) ? null : stackIndex;

        GanttEvent @event = new GanttEvent(
            rowNumber,
            id,
            laneForEvent,
            stackForEvent,
            type.Value,
            row.Description,
            start,
            finish,
            parentId,
            styleKey,
            labelPosition,
            fill,
            stroke,
            row.Visible ?? true,
            sortOrder)
        {
            ActivityId = row.ActivityId,
            DurationText = row.DurationCell.Value,
            DateLabelPosition = dateLabelPosition,
            DateLabelPlacement = dateLabelPlacement
        };

        return new ValidatedRow(id, type, definition, @event, hasError);
    }

    /// <summary>
    /// Validates the <c>StyleKey</c> against the Type and the style registry.
    /// </summary>
    /// <remarks>
    /// A type whose catalogue row requires one (Custom Activity, Custom Milestone)
    /// accepts a supplied key; a supplied key must resolve when the caller supplies
    /// the validated style registry.
    ///
    /// A style-key type whose key does not resolve is a WARNING, not a blocking
    /// error: the key names a user-created style the user may have deleted, and the
    /// engine heals such a row to the type's code-owned default on the next Refresh
    /// (StyleKeyWritePlanner). Blocking here would make the row unrenderable and leave
    /// the sheet carrying a reference to a style that no longer exists -- the dead end
    /// R5.6a removed. A blank key means "use the type default" (owner ruling
    /// 2026-12-05): the cell stays blank and the scene resolves the default preset, so
    /// the ribbon's None item keeps its meaning. The default definition is resolved
    /// here as well, so label and colour validation run against the style the scene
    /// actually renders.
    /// </remarks>
    internal static (string? StyleKey, GanttStyleDefinition? Definition) ValidateStyleKey(
        GanttRowDto row,
        bool styleBlocked,
        EntityTypeDefinition? definition,
        GanttStyleRegistry? styleRegistry,
        Action<string, string, GanttValidationSeverity, string> add)
    {
        string? styleKey = row.StyleKey;
        GanttStyleDefinition? styleDefinition = null;
        if (!styleBlocked && definition is { RequiresStyleKey: true } && styleKey is null)
        {
            // Owner ruling 2026-12-05: a cleared style means "use the type
            // default", not an unconfigured row. Resolve the default preset so
            // label and colour validation run against the style the scene will
            // render. The cell stays blank; the renderer resolves the default.
            if (styleRegistry is not null)
            {
                _ = styleRegistry.TryGet(definition.DefaultStyleKey, out styleDefinition);
            }
        }
        else if (!styleBlocked && styleKey is not null && styleRegistry is not null)
        {
            if (!styleRegistry.TryGet(styleKey, out styleDefinition))
            {
                add(
                    "StyleKey",
                    GanttValidationCodes.StyleKeyUnknown,
                    GanttValidationSeverity.Warning,
                    $"StyleKey '{styleKey}' is not in the configured style catalogue; the built-in default is used until the style is chosen again."
                );
            }
            else if (definition is { RequiresStyleKey: true }
                && !EntityTypeCatalog.IsStyleKeyUsable(definition.Type, styleKey, styleRegistry))
            {
                // R5.23: a style from another family resolves but cannot render this type
                // (a span style on a Delineator offers no corner). Warning, not blocking,
                // because StyleKeyWritePlanner heals the cell to the type default on the
                // same pass; the message is the evidence that the heal was needed.
                add(
                    "StyleKey",
                    GanttValidationCodes.StyleKeyNotAllowedForType,
                    GanttValidationSeverity.Warning,
                    $"StyleKey '{styleKey}' cannot render {definition.DisplayName}; the built-in default is used until a suitable style is chosen."
                );
            }
        }

        return (styleKey, styleDefinition);
    }

    /// <summary>
    /// Validates the optional <c>LabelPosition</c> against the Type or named style.
    /// </summary>
    /// <remarks>
    /// Blank resolves later; otherwise the value must be an exact enum member in the
    /// selected type's or its named style's capability set.
    /// </remarks>
    internal static GanttLabelPosition? ValidateLabelPosition(
        GanttRowDto row,
        bool labelBlocked,
        GanttEntityType? type,
        EntityTypeDefinition? definition,
        GanttStyleDefinition? styleDefinition,
        Action<string, string, GanttValidationSeverity, string> add)
    {
        GanttLabelPosition? labelPosition = null;
        if (
            !labelBlocked
            && row.LabelPositionText is not null
            && type is not null
            && (definition is not { RequiresStyleKey: true } || styleDefinition is not null)
        )
        {
            if (
                !Enum.TryParse(row.LabelPositionText, ignoreCase: false, out GanttLabelPosition parsedLabel) || !Enum.IsDefined(parsedLabel)
            )
            {
                add(
                    "LabelPosition",
                    GanttValidationCodes.UnknownLabelPosition,
                    GanttValidationSeverity.Error,
                    $"Unknown LabelPosition '{row.LabelPositionText}'."
                );
            }
            else
            {
                IReadOnlySet<GanttLabelPosition> allowedLabels = definition!.RequiresStyleKey
                    ? styleDefinition!.AllowedLabelPositions
                    : definition!.AllowedLabelPositions;
                if (type is GanttEntityType.Delineator)
                {
                    // A1: the corner set is the floor for a delineator. A custom
                    // style may narrow within the corners but never offer span
                    // positions that the corner-label builder cannot render.
                    allowedLabels = allowedLabels.Intersect(definition!.AllowedLabelPositions).ToHashSet();
                }
                if (!allowedLabels.Contains(parsedLabel))
                {
                    add(
                        "LabelPosition",
                        GanttValidationCodes.LabelNotAllowedForType,
                        GanttValidationSeverity.Error,
                        $"LabelPosition '{row.LabelPositionText}' is not allowed for this Type."
                    );
                }
                else
                {
                    labelPosition = parsedLabel;
                }
            }
        }

        return labelPosition;
    }

    /// <summary>
    /// Validates the optional <c>DateLabelPosition</c> against the Type's vocabulary.
    /// </summary>
    /// <remarks>
    /// DateLabelPosition (R5.14; delimiter ruling 2026-10-14): blank resolves to Auto.
    /// The cell's vocabulary is type-dependent: a delineator's date label is
    /// positionable, so its cell names a corner from the description label's set;
    /// every other dated type's cell names a which-date choice from the type's
    /// date-mode-derived set. The capability is type-only (R5.14 D4) -- a Custom
    /// Activity style carries no date mode -- so there is no style-resolved branch and
    /// no StyleUnknown refusal, unlike LabelPosition.
    /// </remarks>
    internal static (GanttDateLabelPosition? Position, GanttLabelPosition? Placement) ValidateDateLabelPosition(
        GanttRowDto row,
        bool dateLabelBlocked,
        GanttEntityType? type,
        Action<string, string, GanttValidationSeverity, string> add)
    {
        GanttDateLabelPosition? dateLabelPosition = null;
        GanttLabelPosition? dateLabelPlacement = null;
        if (!dateLabelBlocked && row.DateLabelPositionText is not null && type is not null)
        {
            if (type.Value == GanttEntityType.Delineator)
            {
                if (!Enum.TryParse(row.DateLabelPositionText, ignoreCase: false, out GanttLabelPosition parsedPlacement) || !Enum.IsDefined(parsedPlacement))
                {
                    add(
                        "DateLabelPosition",
                        GanttValidationCodes.UnknownDateLabelPosition,
                        GanttValidationSeverity.Error,
                        $"Unknown DateLabelPosition '{row.DateLabelPositionText}'.");
                }
                else if (!EntityTypeCatalog.IsDateLabelPlacementAllowed(type.Value, parsedPlacement))
                {
                    add(
                        "DateLabelPosition",
                        GanttValidationCodes.DateLabelNotAllowedForType,
                        GanttValidationSeverity.Error,
                        $"DateLabelPosition '{row.DateLabelPositionText}' is not allowed for this Type.");
                }
                else
                {
                    dateLabelPlacement = parsedPlacement;
                }
            }
            else if (!Enum.TryParse(row.DateLabelPositionText, ignoreCase: false, out GanttDateLabelPosition parsedDateLabel) || !Enum.IsDefined(parsedDateLabel))
            {
                add(
                    "DateLabelPosition",
                    GanttValidationCodes.UnknownDateLabelPosition,
                    GanttValidationSeverity.Error,
                    $"Unknown DateLabelPosition '{row.DateLabelPositionText}'.");
            }
            else if (!EntityTypeCatalog.IsDateLabelPositionAllowed(type.Value, parsedDateLabel))
            {
                add(
                    "DateLabelPosition",
                    GanttValidationCodes.DateLabelNotAllowedForType,
                    GanttValidationSeverity.Error,
                    $"DateLabelPosition '{row.DateLabelPositionText}' is not allowed for this Type.");
            }
            else
            {
                dateLabelPosition = parsedDateLabel;
            }
        }

        return (dateLabelPosition, dateLabelPlacement);
    }

    /// <summary>
    /// Validates the two optional colour overrides.
    /// </summary>
    /// <remarks>
    /// Format plus type capability, or the selected Custom style's capability. A
    /// Custom row with an unresolved style remains blocked by StyleKeyUnknown and
    /// receives no colour-capability finding.
    /// </remarks>
    internal static (string? Fill, string? Stroke) ValidateColours(
        GanttRowDto row,
        bool fillBlocked,
        bool strokeBlocked,
        GanttEntityType? type,
        EntityTypeDefinition? definition,
        GanttStyleDefinition? styleDefinition,
        Action<string, string, GanttValidationSeverity, string> add) =>
        (
            fillBlocked ? null : ValidateColour(row.FillColourText, isFill: true, type, definition, styleDefinition, add),
            strokeBlocked ? null : ValidateColour(row.StrokeColourText, isFill: false, type, definition, styleDefinition, add)
        );

    /// <summary>Validates the optional <c>SortOrder</c> as a non-negative invariant int.</summary>
    internal static int? ValidateSortOrder(
        GanttRowDto row,
        Action<string, string, GanttValidationSeverity, string> add)
    {
        int? sortOrder = null;
        if (row.SortOrder is not null)
        {
            if (!int.TryParse(row.SortOrder, NumberStyles.Integer, CultureInfo.InvariantCulture, out int parsedSort) || parsedSort < 0)
            {
                add(
                    "SortOrder",
                    GanttValidationCodes.BadSortOrder,
                    GanttValidationSeverity.Error,
                    $"SortOrder '{row.SortOrder}' must be a non-negative integer."
                );
            }
            else
            {
                sortOrder = parsedSort;
            }
        }

        return sortOrder;
    }

    /// <summary>
    /// Validates the date columns against the Type's <see cref="EntityDateMode"/>.
    /// </summary>
    /// <remarks>
    /// A date column the Type does not read is cleared here so geometry never sees a
    /// value the contract does not use; ClassifyCellState has already reported and
    /// blocked any supplied value on that column.
    /// </remarks>
    internal static (DateOnly? Start, DateOnly? Finish) ValidateDates(
        GanttRowDto row,
        EntityTypeDefinition? definition,
        bool startBlocked,
        bool finishBlocked,
        bool startRelevant,
        bool finishRelevant,
        Action<string, string, GanttValidationSeverity, string> add)
    {
        DateOnly? start = row.Start;
        DateOnly? finish = row.Finish;
        if (definition is not null)
        {
            switch (definition.DateMode)
            {
                // EntityDateMode.None reads neither date, so ClassifyCellState
                // has already reported any supplied Start or Finish as
                // NotUsedByType and blocked it; the clearing below handles the
                // geometry side. Nothing else is owed here.
                case EntityDateMode.None:
                    break;
                case EntityDateMode.StartFinish:
                    if (!startBlocked && start is null)
                    {
                        add("Start", GanttValidationCodes.StartRequired, GanttValidationSeverity.Error, "Start is required for this Type.");
                    }

                    if (!finishBlocked && finish is null)
                    {
                        add(
                            "Finish",
                            GanttValidationCodes.FinishRequired,
                            GanttValidationSeverity.Error,
                            "Finish is required for this Type."
                        );
                    }
                    else if (!finishBlocked && start is not null && finish is not null && start.Value > finish.Value)
                    {
                        add(
                            "Finish",
                            GanttValidationCodes.StartAfterFinish,
                            GanttValidationSeverity.Error,
                            "Start must not be after Finish."
                        );
                    }

                    break;
                case EntityDateMode.StartOnly:
                    if (!startBlocked && start is null)
                    {
                        add(
                            "Start",
                            GanttValidationCodes.StartRequiredForPoint,
                            GanttValidationSeverity.Error,
                            "Start is the single date for this Type and is required."
                        );
                    }

                    break;
                default:
                    break;
            }
        }

        if (!startRelevant)
        {
            start = null;
        }

        if (!finishRelevant)
        {
            finish = null;
        }

        return (start, finish);
    }

    /// <summary>
    /// Validates the optional <c>ParentId</c> against the child-capability matrix.
    /// </summary>
    /// <remarks>
    /// ParentId (R4.7A D9). Two cases, split by the child-capability matrix
    /// rather than by `isCriticalInterval`:
    ///   * a Critical Interval MAY carry a parent, but no longer REQUIRES one;
    ///   * any other child-capable type may carry one -- a top-level row simply
    ///     leaves it blank, which is what makes a promoted child valid again
    ///     after its parent is deleted;
    ///   * a type the matrix excludes still reports NotUsedByType.
    /// The `isCriticalInterval` branch used to make ParentId mandatory for that
    /// one type. That contradicted <see cref="EntityHierarchyCatalog"/>, whose
    /// pre-R5.3 matrix listed CriticalInterval among the types that may own
    /// children -- a rule the R5.3 owner ruling (2026-10-10) withdrew, making
    /// the interval child-only and never an owner -- and it contradicted
    /// <c>EntityProjection</c>, which resolves such a child onto the interval's
    /// own lane. The requirement therefore made the catalogue's entry and the
    /// projection's boundary unreachable. A blank ParentId is now legal for
    /// every child-capable type, and no Critical Interval may parent anything:
    /// the capability itself is gone (R5.3 D1), so the depth rule below only
    /// ever evaluates activity-type parents.
    /// The previous `else if (parentText is not null)` branch was reached by any
    /// non-critical row, so a child-capable span carrying a real ParentId emitted
    /// a spurious "not used by this Type" warning *alongside* its legitimate
    /// ParentUnknown error. `parentRelevant` is the same flag ClassifyCellState
    /// used above, so the two decisions cannot disagree.
    /// </remarks>
    internal static GanttRowId? ValidateParentId(
        GanttRowDto row,
        bool parentBlocked,
        bool parentRelevant,
        Action<string, string, GanttValidationSeverity, string> add)
    {
        GanttRowId? parentId = null;
        string? parentText = row.ParentId;
        if (!parentBlocked && parentRelevant)
        {
            // Optional for every child-capable type: blank means top-level, which
            // is valid. A supplied value must parse, and is then resolved against
            // the batch by the cross-row parent pass.
            if (parentText is not null
                && (!GanttRowId.TryParse(parentText, out GanttRowId? parentParsed) || parentParsed is null))
            {
                add(
                    "ParentId",
                    GanttValidationCodes.ParentMissingOrMalformed,
                    GanttValidationSeverity.Error,
                    "ParentId must be blank or a well-formed row Id."
                );
            }
            else if (parentText is not null)
            {
                _ = GanttRowId.TryParse(parentText, out parentId);
            }
        }
        // No "not used by this Type" arm here either: a supplied ParentId on a
        // type the hierarchy matrix excludes is non-empty and irrelevant, so
        // ClassifyCellState has already reported it and blocked it.

        return parentId;
    }

    internal static string? ValidateColour(
        string? text,
        bool isFill,
        GanttEntityType? type,
        EntityTypeDefinition? definition,
        GanttStyleDefinition? styleDefinition,
        Action<string, string, GanttValidationSeverity, string> add)
    {
        if (text is null || type is null || definition is null)
        {
            return null;
        }

        string field = isFill ? "FillColour" : "StrokeColour";
        if (!IsHexColour(text))
        {
            add(
                field,
                GanttValidationCodes.BadColourFormat,
                GanttValidationSeverity.Error,
                $"{field} '{text}' must be '#RRGGBB' or '#RRGGBBAA'.");
            return null;
        }

        if (definition.RequiresStyleKey && styleDefinition is null)
        {
            return null;
        }

        // No "no registry" case is owed here: `styleDefinition` is assigned in
        // exactly one place -- the registry lookup in the caller -- so it can
        // only be non-null when a registry was supplied, and a style-key type
        // with no registry already returned at the guard above. The pre-R2.9
        // compatibility behaviour is therefore that guard: the colour is
        // dropped rather than validated. Mutation testing marked the old
        // compatibility return `NoCoverage` for the same reason.
        EntityColourCapability capability = definition.RequiresStyleKey
            ? styleDefinition?.ColourCapability ?? EntityColourCapability.None
            : definition.ColourCapability;
        bool allowed = isFill
            ? capability.HasFlag(EntityColourCapability.Fill)
            : capability.HasFlag(EntityColourCapability.Stroke) || capability.HasFlag(EntityColourCapability.Hatch);
        if (!allowed)
        {
            add(
                field,
                GanttValidationCodes.ColourNotAllowedForType,
                GanttValidationSeverity.Error,
                $"{field} is not allowed for Type '{definition.DisplayName}'."
            );
            return null;
        }

        return text.ToUpperInvariant();
    }

    // One grammar, shared with the style and theme paths: ColourHex accepts
    // #RRGGBB and #RRGGBBAA and requires uppercase, so normalise case first.
    // The length guard keeps a row override to those two forms -- no whitespace.

    internal static bool IsHexColour(string text) =>
        (text.Length == 7 || text.Length == 9)
        && ColourHex.TryParse(text.ToUpperInvariant(), out _);
}

/// <summary>Per-row state threaded between the field pass and the cross-row pass.</summary>
internal sealed record ValidatedRow(
    GanttRowId? Id,
    GanttEntityType? Type,
    EntityTypeDefinition? Definition,
    GanttEvent? Event,
    bool HasBlockingError
);
