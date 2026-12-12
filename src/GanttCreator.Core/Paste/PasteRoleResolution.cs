namespace GanttCreator.Core.Paste;

/// <summary>Column-role resolution for pasted activity lists.</summary>
internal static class PasteRoleResolution
{
    /// <summary>
    /// Drops header-mapped columns whose values contradict the header, and columns that are empty
    /// throughout, keeping the rest of the mapping.
    /// </summary>
    /// <remarks>
    /// A description column holding only dates, a date column holding no date at all, or any mapped
    /// column with no value in the whole table is not a column of that kind. Dropping it is silent:
    /// the remaining columns are what the user pasted. When the drop leaves no date column, a
    /// preview reason is added so the quick path cannot run on a mapping that cannot place a row.
    /// </remarks>
    /// <param name="roles">The roles read from the header.</param>
    /// <param name="lines">The scanned lines.</param>
    /// <param name="dataStart">The index of the first row under the header.</param>
    /// <param name="options">The parse options, for the date grouping the values were read with.</param>
    /// <param name="previewReasons">The reason list a dropped date column reports into.</param>
    /// <returns>The refined roles.</returns>
    internal static RoleMap RefineAgainstData(
        RoleMap roles,
        IReadOnlyList<ScannedLine> lines,
        int dataStart,
        PasteParseOptions options,
        List<string> previewReasons)
    {
        RoleMap refined = roles with
        {
            ActivityId = Keep(roles.ActivityId, static _ => true),
            Description = Keep(roles.Description, static _ => true),
            Start = KeepDate(roles.Start),
            Finish = KeepDate(roles.Finish),
            Wbs = Keep(roles.Wbs, static _ => true),
            ActivityType = Keep(roles.ActivityType, static _ => true),
        };

        if (refined.Start is null && refined.Finish is null)
        {
            previewReasons.Add("The header's date columns do not match the rows beneath them.");
        }

        return refined;

        // A column survives when it holds at least one value, and — for a date column — at least one
        // value that parses. A column with no value anywhere is the owner's "a column says
        // description but values are empty" discard case, and it holds for every role: an
        // all-empty column is not a column of that kind.
        //
        // A contradiction needs more than one witness: with a single row, "a text column labelled
        // Start" and "a typo in the only date" are the same input, and dropping the column would
        // replace an actionable malformed-row reason with silence. So a date column is dropped only
        // when at least two values were seen and none of them is a date.
        int? Keep(int? index, Func<string, bool> matches)
        {
            if (index is not int column)
            {
                return null;
            }

            int seen = 0;
            bool anyMatch = false;
            for (int i = dataStart; i < lines.Count; i++)
            {
                string cell = column < lines[i].Fields.Length ? lines[i].Fields[column] : string.Empty;
                if (string.IsNullOrWhiteSpace(cell))
                {
                    continue;
                }

                seen++;
                anyMatch |= matches(cell);
            }

            return seen > 0 && (anyMatch || seen < 2) ? index : null;
        }

        int? KeepDate(int? index)
        {
            // A serial outside Excel's range is still a date the user typed: it must survive as a
            // malformed row with its own reason, so it counts as date-like. Only a cell that is not a
            // date under any accepted family contradicts a date header.
            return Keep(
                index,
                cell => PasteDateParser.Parse(cell, options.DateGrouping, options.DateGroupingIsExplicit).Status
                    != PasteDateStatus.Malformed);
        }
    }

    internal static RoleMap? ResolveRoles(
        int width,
        string[]? headerFields,
        PasteColumnRole[]? headerRoles,
        PasteParseOptions options,
        List<string> previewReasons,
        out string? problem)
    {
        problem = null;
        if (width <= 1)
        {
            problem = "A single column cannot supply a date.";
            return null;
        }

        if (headerRoles is null)
        {
            if (width == 2)
            {
                return new RoleMap(null, 0, 1, null, null, null);
            }

            if (width == 3)
            {
                return new RoleMap(null, 0, 1, 2, null, null);
            }

            previewReasons.Add("Four or more columns without a header open the preview.");
            return new RoleMap(0, 1, 2, 3, null, null);
        }

        int? activityId = null;
        int? description = null;
        int? genericStart = null;
        int? genericFinish = null;
        int? plannedStart = null;
        int? plannedFinish = null;
        int? actualStart = null;
        int? actualFinish = null;
        int? wbs = null;
        int? activityType = null;
        bool bareId = false;
        bool hasEarlyLate = false;
        int activityIdCount = 0;
        int descriptionCount = 0;

        for (int i = 0; i < headerRoles.Length; i++)
        {
            switch (headerRoles[i])
            {
                case PasteColumnRole.ActivityId:
                    activityIdCount++;
                    activityId = i;
                    bareId |= headerFields is not null
                        && PasteTableShape.IsBareIdHeader(headerFields[i]);
                    break;
                case PasteColumnRole.Description:
                    descriptionCount++;
                    description = i;
                    break;
                case PasteColumnRole.Start:
                    genericStart ??= i;
                    break;
                case PasteColumnRole.PlannedStart:
                    plannedStart ??= i;
                    break;
                case PasteColumnRole.ActualStart:
                    actualStart ??= i;
                    break;
                case PasteColumnRole.Finish:
                    genericFinish ??= i;
                    break;
                case PasteColumnRole.PlannedFinish:
                    plannedFinish ??= i;
                    break;
                case PasteColumnRole.ActualFinish:
                    actualFinish ??= i;
                    break;
                case PasteColumnRole.Wbs:
                    wbs = i;
                    break;
                case PasteColumnRole.ActivityType:
                    activityType = i;
                    break;
                case PasteColumnRole.EarlyStart:
                case PasteColumnRole.LateStart:
                case PasteColumnRole.EarlyFinish:
                case PasteColumnRole.LateFinish:
                    hasEarlyLate = true;
                    break;
                case PasteColumnRole.Ignore:
                    break;
                default:
                    break;
            }
        }

        bool hasPlannedDates = genericStart is not null || genericFinish is not null
            || plannedStart is not null || plannedFinish is not null;
        bool hasActualDates = actualStart is not null || actualFinish is not null;
        bool hasBothDateSets = hasPlannedDates && hasActualDates;
        bool wantsActual = options.DateRole == PasteDateRole.Actual;

        int? start = wantsActual
            ? actualStart ?? plannedStart ?? genericStart
            : plannedStart ?? genericStart ?? actualStart;
        int? finish = wantsActual
            ? actualFinish ?? plannedFinish ?? genericFinish
            : plannedFinish ?? genericFinish ?? actualFinish;

        if (activityIdCount > 1)
        {
            problem = "The Activity ID header resolves more than once.";
            return null;
        }

        if (descriptionCount > 1)
        {
            problem = "The description header resolves more than once.";
            return null;
        }

        // Owner ruling 2026-12-04: a description column is optional when a date pair is mapped, so
        // a two-column Start/Finish export pastes instead of being refused. GanttRowValidator has
        // always documented Description as optional for every type, so no schema rule moves; the
        // only requirement left is a date, because a row without one has no geometry.
        if (start is null && finish is null)
        {
            problem = "The header has no start or finish column.";
            return null;
        }

        if (!options.IncludeActivityId)
        {
            activityId = null;
        }

        int unknownLabels = 0;
        for (int i = 0; i < headerRoles.Length; i++)
        {
            if (headerRoles[i] == PasteColumnRole.Ignore
                && headerFields is not null
                && !string.IsNullOrWhiteSpace(headerFields[i]))
            {
                unknownLabels++;
            }
        }

        if (unknownLabels > 0)
        {
            previewReasons.Add("A column label is not recognised and is skipped.");
        }

        if (hasBothDateSets && options.DateRole == PasteDateRole.Auto)
        {
            previewReasons.Add("Both planned and actual date sets are mapped.");
        }

        if (options.DateRole == PasteDateRole.Actual && !hasActualDates)
        {
            previewReasons.Add("The actual date columns are not mapped.");
        }

        if (options.DateRole == PasteDateRole.Planned && !hasPlannedDates)
        {
            previewReasons.Add("The planned date columns are not mapped.");
        }

        if (hasEarlyLate)
        {
            previewReasons.Add("Early or late date columns open the preview.");
        }

        if (width == 4 && activityId is null)
        {
            previewReasons.Add("A four-column payload needs an Activity ID header.");
        }

        if (bareId)
        {
            previewReasons.Add("A bare Id header is mapped only in the preview.");
        }

        return new RoleMap(activityId, description, start, finish, wbs, activityType);
    }
    internal static bool HasDataAtOrAfter(
        IReadOnlyList<ScannedLine> lines,
        int startIndex,
        RoleMap roles,
        PasteProfile profile)
    {
        for (int i = startIndex; i < lines.Count; i++)
        {
            if (PasteTableShape.IsAllEmpty(lines[i].Fields))
            {
                continue;
            }

            if (profile == PasteProfile.P6 && IsWbsRow(lines[i].Fields, roles, profile))
            {
                return true;
            }

            if (HasAnyDate(lines[i].Fields, roles))
            {
                return true;
            }
        }

        return false;
    }

    internal static bool IsWbsRow(string[] fields, RoleMap roles, PasteProfile profile)
    {
        if (profile != PasteProfile.P6)
        {
            return false;
        }

        bool hasWbsCell = roles.Wbs is int wbs
            && !string.IsNullOrWhiteSpace(fields[wbs]);
        bool hasWbsType = roles.ActivityType is int activityType
            && PasteTableShape.IsWbsActivityType(fields[activityType]);
        bool hasHierarchicalId = roles.ActivityId is int id
            && PasteTableShape.IsWbsCode(fields[id]);
        bool dated = HasAnyDate(fields, roles);

        return hasWbsType
            || (!dated && (hasWbsCell || hasHierarchicalId));
    }

    internal static bool HasAnyDate(string[] fields, RoleMap roles)
    {
        bool hasStart = roles.Start is int start
            && !string.IsNullOrWhiteSpace(fields[start]);
        bool hasFinish = roles.Finish is int finish
            && !string.IsNullOrWhiteSpace(fields[finish]);
        return hasStart || hasFinish;
    }

}

internal sealed record RoleMap(
    int? ActivityId,
    int? Description,
    int? Start,
    int? Finish,
    int? Wbs,
    int? ActivityType);
