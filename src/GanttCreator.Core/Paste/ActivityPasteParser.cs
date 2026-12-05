namespace GanttCreator.Core.Paste;

/// <summary>
/// The single Core entry point for a pasted activity list. It infers the delimiter,
/// finds the header, detects the profile, classifies blank/footer/WBS rows, parses
/// dates, classifies activities and milestones, builds draft rows and runs draft-only
/// validation. Pure and Office-free.
/// </summary>
public static class ActivityPasteParser
{
    private static readonly (PasteDelimiter Delimiter, char Separator)[] _delimiters =
    [
        (PasteDelimiter.Tab, '\t'),
        (PasteDelimiter.Comma, ','),
        (PasteDelimiter.Semicolon, ';'),
    ];

    /// <summary>
    /// Parses clipboard text into draft rows.
    /// </summary>
    /// <param name="clipboardText">The plain-text clipboard payload.</param>
    /// <param name="options">The parse options, or <see langword="null"/> for the quick defaults.</param>
    /// <returns>The parse result, including a typed refusal when no write is possible.</returns>
    public static PasteParseResult Parse(string? clipboardText, PasteParseOptions? options = null)
    {
        PasteParseOptions effective = options ?? PasteParseOptions.QuickDefault;
        if (string.IsNullOrWhiteSpace(clipboardText))
        {
            return Refuse(
                PasteRefusalKind.UnsupportedFormat,
                "The clipboard does not contain a pasted table.");
        }

        string text = clipboardText.TrimStart('\uFEFF');
        Candidate? candidate = SelectCandidate(text);
        if (candidate is null || candidate.Lines.Count == 0)
        {
            return Refuse(
                PasteRefusalKind.UnsupportedFormat,
                "The clipboard text is not a two-to-four-column table.");
        }

        IReadOnlyList<ScannedLine> lines = candidate.Lines;
        (int? headerIndex, int headerCandidates) = FindHeader(lines);
        PasteColumnRole[]? headerRoles =
            headerIndex is int header ? ReadRoles(lines[header].Fields) : null;

        bool hasP6HeaderSignal = headerRoles is not null && HasP6HeaderSignal(headerRoles);
        bool hasMarker = HasActualMarker(lines, headerIndex);
        PasteProfile profile = effective.ProfileOverride
            ?? (hasP6HeaderSignal || hasMarker ? PasteProfile.P6 : PasteProfile.Generic);

        List<string> previewReasons = [];
        if (headerCandidates > 1)
        {
            previewReasons.Add("More than one candidate header row.");
        }

        if (effective.ProfileOverride is null && !hasP6HeaderSignal && !hasMarker)
        {
            profile = PasteProfile.Generic;
        }

        RoleMap? roles = ResolveRoles(
            lines[headerIndex ?? FirstNonBlankLine(lines)].Fields.Length,
            headerIndex is int headerFieldsIndex ? lines[headerFieldsIndex].Fields : null,
            headerRoles,
            effective,
            previewReasons,
            out string? roleProblem);
        if (roles is null)
        {
            return Refuse(
                PasteRefusalKind.UnsupportedFormat,
                roleProblem ?? "No two-to-four-column mapping was found.",
                profile,
                candidate.Delimiter);
        }

        int dataStart = headerIndex is int headerLine ? headerLine + 1 : 0;
        if (headerIndex is null)
        {
            while (dataStart < lines.Count
                && !PasteTableShape.IsAllEmpty(lines[dataStart].Fields)
                && PasteTableShape.IsMetadataLine(lines[dataStart].Fields))
            {
                dataStart++;
            }
        }

        // Owner ruling 2026-12-05: the header is kept, but a mapped column whose values contradict
        // it — or that is empty throughout — is dropped, and the rest of the table pastes. Only
        // when no date column survives does the result need the preview. The check reads the rows
        // under the header, which is why it cannot live in ResolveRoles.
        if (headerRoles is not null)
        {
            roles = RefineAgainstData(roles, lines, dataStart, effective, previewReasons);
        }

        List<PasteDraftRow> rows = [];
        for (int i = 0; i < dataStart; i++)
        {
            bool metadata = PasteTableShape.IsMetadataLine(lines[i].Fields);
            if (i != headerIndex && !metadata && !PasteTableShape.IsAllEmpty(lines[i].Fields))
            {
                previewReasons.Add("An unrecognized line appears before the header.");
            }

            rows.Add(new PasteDraftRow
            {
                InputLineNumber = lines[i].InputLineNumber,
                Kind = i == headerIndex ? PasteRowKind.Header : PasteRowKind.Preamble,
                IsIncluded = false,
            });
        }

        bool footerMode = false;
        for (int i = dataStart; i < lines.Count; i++)
        {
            ScannedLine line = lines[i];
            if (PasteTableShape.IsAllEmpty(line.Fields))
            {
                rows.Add(StructuralRow(line, PasteRowKind.Blank, effective.BlankRows == PasteBlankRowHandling.Spacer));
                continue;
            }

            if (footerMode)
            {
                rows.Add(StructuralRow(line, PasteRowKind.Footer, effective.FooterRows == PasteFooterRowHandling.Spacer));
                continue;
            }

            bool wbs = profile == PasteProfile.P6 && IsWbsRow(line.Fields, roles, profile);
            if (wbs)
            {
                rows.Add(EvaluateWbsRow(line, roles, effective, previewReasons));
                continue;
            }

            // A row is data-shaped when it carries a date. The description was required here until
            // the optional-description ruling (2026-12-04); keeping it would refuse every row of a
            // Start/Finish export, and making it the sole test would turn a description-only
            // footer line into data, so the date is the discriminator.
            bool dataShaped = HasAnyDate(line.Fields, roles);
            bool dataFollows = HasDataAtOrAfter(lines, i + 1, roles, profile);

            if (!dataShaped && !dataFollows)
            {
                footerMode = true;
                rows.Add(StructuralRow(line, PasteRowKind.Footer, effective.FooterRows == PasteFooterRowHandling.Spacer));
                continue;
            }

            if (!dataShaped)
            {
                rows.Add(new PasteDraftRow
                {
                    InputLineNumber = line.InputLineNumber,
                    Kind = PasteRowKind.Malformed,
                    Reason = "The row is not a data row.",
                    IsIncluded = false,
                });
                continue;
            }

            rows.Add(EvaluateDataRow(line, roles, effective, previewReasons));
        }

        if (rows.Count(row => row.IsIncluded) > PasteLimits.MaxRows)
        {
            return Finish(
                profile,
                candidate.Delimiter,
                rows,
                PasteRefusalKind.TooManyRows,
                $"The paste has more than {PasteLimits.MaxRows} rows.",
                previewReasons);
        }

        ApplyValidation(rows);

        int rowsToWrite = rows.Count(row => row.IsIncluded && row.IsValid);
        PasteRefusalKind? refusal = null;
        string? refusalMessage = null;
        if (rowsToWrite == 0)
        {
            refusal = PasteRefusalKind.NoDataRows;
            refusalMessage = "No row can be written.";
        }
        else if (rows.Any(row => row.Kind == PasteRowKind.Malformed))
        {
            previewReasons.Add("A line cannot be read as a data row.");
        }

        if (rows.Any(row => row.Kind == PasteRowKind.Invalid || (row.Kind == PasteRowKind.Data && !row.IsValid)))
        {
            previewReasons.Add("A row fails validation.");
        }

        if (refusal == PasteRefusalKind.NoDataRows)
        {
            previewReasons.Add("No row can be written.");
        }

        // A header-mapped table names every column, so its width is not a guess: the silent path
        // is gated by the preview reasons instead (an unrecognised label, an ambiguity, a refusal).
        bool highConfidence = refusal is null
            && previewReasons.Count == 0
            && candidate.Consistent
            && (headerRoles is not null || candidate.Width is >= 2 and <= 4);

        return Finish(
            profile,
            candidate.Delimiter,
            rows,
            refusal,
            refusalMessage,
            previewReasons,
            highConfidence);
    }

    private static Candidate? SelectCandidate(string text)
    {
        Candidate? best = null;
        foreach ((PasteDelimiter delimiter, char separator) in _delimiters)
        {
            ScanOutcome scan = PasteTextScanner.Scan(text, separator);
            if (scan.UnterminatedQuote || scan.BareQuote)
            {
                continue;
            }

            IReadOnlyList<ScannedLine> trimmed = PasteTableShape.TrimColumns(scan.Lines);
            if (!TryMeasure(trimmed, out int width, out bool consistent, out int counted))
            {
                continue;
            }

            Candidate candidate = new(delimiter, trimmed, width, consistent, counted);
            if (consistent && width is >= 2 and <= 4)
            {
                return candidate;
            }

            if (best is null || Score(candidate) > Score(best))
            {
                best = candidate;
            }
        }

        return best;
    }

    private static int Score(Candidate candidate) =>
        (candidate.Consistent ? 1000 : 0)
        + (candidate.Width is >= 2 and <= 4 ? 100 : 0)
        + Math.Min(candidate.CountedLines, 99);

    /// <summary>
    /// Measures one candidate: <c>consistent</c> means every content line has the same column
    /// count. The two-to-four column rule is a candidate *preference*, not part of consistency,
    /// so a header-mapped five-column table can still reach the quick path.
    /// </summary>
    private static bool TryMeasure(
        IReadOnlyList<ScannedLine> lines,
        out int width,
        out bool consistent,
        out int counted)
    {
        width = 0;
        counted = 0;
        foreach (ScannedLine line in lines)
        {
            if (PasteTableShape.IsAllEmpty(line.Fields)
                || PasteTableShape.IsMetadataLine(line.Fields))
            {
                continue;
            }

            counted++;
            width = Math.Max(width, line.Fields.Length);
        }

        if (counted == 0)
        {
            consistent = false;
            return false;
        }

        consistent = true;
        foreach (ScannedLine line in lines)
        {
            if (PasteTableShape.IsAllEmpty(line.Fields)
                || PasteTableShape.IsMetadataLine(line.Fields))
            {
                continue;
            }

            if (line.Fields.Length != width)
            {
                consistent = false;
                break;
            }
        }

        return true;
    }

    private static (int? Index, int Count) FindHeader(IReadOnlyList<ScannedLine> lines)
    {
        int? index = null;
        int count = 0;
        int seen = 0;

        for (int i = 0; i < lines.Count && seen < PasteLimits.MaxHeaderScanRows; i++)
        {
            if (PasteTableShape.IsAllEmpty(lines[i].Fields))
            {
                continue;
            }

            seen++;
            if (PasteTableShape.IsMetadataLine(lines[i].Fields))
            {
                continue;
            }

            if (PasteTableShape.TryReadHeader(lines[i].Fields, out _))
            {
                index = i;
                count++;
                continue;
            }

            break;
        }

        return (index, count);
    }

    private static PasteColumnRole[] ReadRoles(string[] fields)
    {
        _ = PasteTableShape.TryReadHeader(fields, out PasteColumnRole[] roles);
        return roles;
    }

    private static bool HasP6HeaderSignal(PasteColumnRole[] roles)
    {
        bool hasActivityId = false;
        bool hasDescription = false;
        bool hasDate = false;

        foreach (PasteColumnRole role in roles)
        {
            if (role is PasteColumnRole.Wbs
                or PasteColumnRole.ActivityType
                or PasteColumnRole.PlannedStart
                or PasteColumnRole.PlannedFinish
                or PasteColumnRole.ActualStart
                or PasteColumnRole.ActualFinish)
            {
                return true;
            }

            if (role == PasteColumnRole.ActivityId)
            {
                hasActivityId = true;
            }
            else if (role == PasteColumnRole.Description)
            {
                hasDescription = true;
            }
            else if (role is PasteColumnRole.Start or PasteColumnRole.Finish)
            {
                hasDate = true;
            }
        }

        return hasActivityId && hasDescription && hasDate;
    }

    private static bool HasActualMarker(IReadOnlyList<ScannedLine> lines, int? headerIndex)
    {
        for (int i = 0; i < lines.Count; i++)
        {
            if (i == headerIndex)
            {
                continue;
            }

            foreach (string field in lines[i].Fields)
            {
                if (PasteDateParser.Parse(field, PasteDateGrouping.DayFirst, groupingIsExplicit: true).IsActual)
                {
                    return true;
                }
            }
        }

        return false;
    }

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
    private static RoleMap RefineAgainstData(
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

    private static RoleMap? ResolveRoles(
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


    private static bool HasDataAtOrAfter(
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

    private static bool IsWbsRow(string[] fields, RoleMap roles, PasteProfile profile)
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

    private static bool HasAnyDate(string[] fields, RoleMap roles)
    {
        bool hasStart = roles.Start is int start
            && !string.IsNullOrWhiteSpace(fields[start]);
        bool hasFinish = roles.Finish is int finish
            && !string.IsNullOrWhiteSpace(fields[finish]);
        return hasStart || hasFinish;
    }

    private static PasteDraftRow EvaluateWbsRow(
        ScannedLine line,
        RoleMap roles,
        PasteParseOptions options,
        List<string> previewReasons)
    {
        // "Dated" means the row carries a date, not that it is data-shaped: with the description
        // now optional, a WBS summary row carrying only text must stay a structural row.
        bool dated = HasAnyDate(line.Fields, roles);
        return options.WbsRows switch
        {
            PasteWbsRowHandling.Ignore => new PasteDraftRow
            {
                InputLineNumber = line.InputLineNumber,
                Kind = PasteRowKind.Wbs,
                Reason = "WBS row ignored.",
                IsIncluded = false,
            },
            PasteWbsRowHandling.Activity => dated
                ? EvaluateDataRow(line, roles, options, previewReasons)
                : StructuralRow(line, PasteRowKind.Wbs, included: true),
            PasteWbsRowHandling.Spacer => StructuralRow(
                line,
                PasteRowKind.Wbs,
                included: true,
                warning: dated ? "WBS row written as Spacer; its dates are ignored." : null),
            _ => StructuralRow(line, PasteRowKind.Wbs, included: true),
        };
    }

    private static PasteDraftRow EvaluateDataRow(
        ScannedLine line,
        RoleMap roles,
        PasteParseOptions options,
        List<string> previewReasons)
    {
        string description = roles.Description is int descriptionIndex
            ? PasteTableShape.NormalizeDescription(line.Fields[descriptionIndex])
            : string.Empty;
        string? activityId = roles.ActivityId is int id
            ? line.Fields[id].Replace('\u00A0', ' ').Trim()
            : null;
        if (activityId is { Length: 0 })
        {
            activityId = null;
        }

        string startRaw = roles.Start is int startIndex
            ? line.Fields[startIndex]
            : string.Empty;
        string finishRaw = roles.Finish is int finishIndex
            ? line.Fields[finishIndex]
            : string.Empty;

        PasteDateParseResult start = PasteDateParser.Parse(
            startRaw, options.DateGrouping, options.DateGroupingIsExplicit);
        PasteDateParseResult finish = PasteDateParser.Parse(
            finishRaw, options.DateGrouping, options.DateGroupingIsExplicit);

        List<string> warnings = [];
        if (start.RequiresPreview || finish.RequiresPreview)
        {
            previewReasons.Add("A numeric date is ambiguous.");
            warnings.Add("Ambiguous date grouping.");
        }

        if (start.HadTime || finish.HadTime)
        {
            warnings.Add("A trailing time was dropped.");
        }

        if (start.IsSerial || finish.IsSerial)
        {
            warnings.Add("An Excel serial date was interpreted.");
        }

        if (start.Status is PasteDateStatus.Malformed or PasteDateStatus.OutOfRange
            || finish.Status is PasteDateStatus.Malformed or PasteDateStatus.OutOfRange)
        {
            string reason = start.Status == PasteDateStatus.OutOfRange
                || finish.Status == PasteDateStatus.OutOfRange
                ? "A date is outside Excel's supported range."
                : "A date cannot be parsed.";
            return new PasteDraftRow
            {
                InputLineNumber = line.InputLineNumber,
                Kind = PasteRowKind.Malformed,
                ActivityId = activityId,
                Description = description,
                Reason = reason,
                IsIncluded = false,
            };
        }

        DateOnly? parsedStart = start.Date;
        DateOnly? parsedFinish = finish.Date;
        bool startActual = start.IsActual;
        bool finishActual = finish.IsActual;

        if (parsedStart is null && parsedFinish is not null)
        {
            parsedStart = parsedFinish;
            parsedFinish = null;
            startActual = finishActual;
            finishActual = false;
            warnings.Add("A lone finish date was moved to Start.");
        }

        // A blank description CELL in a table that has a description column is still a malformed
        // row, so a half-copied list cannot slip through. A table with no description column is a
        // supported payload (owner ruling 2026-12-04) and its rows are complete without one.
        if (roles.Description is not null && description.Length == 0)
        {
            return new PasteDraftRow
            {
                InputLineNumber = line.InputLineNumber,
                Kind = PasteRowKind.Malformed,
                ActivityId = activityId,
                Reason = "The row has no description.",
                IsIncluded = false,
            };
        }

        if (description.Length > PasteLimits.MaxDescriptionLength)
        {
            previewReasons.Add("A description exceeds the quick-path cap.");
            return new PasteDraftRow
            {
                InputLineNumber = line.InputLineNumber,
                Kind = PasteRowKind.Invalid,
                ActivityId = activityId,
                Description = description,
                Start = parsedStart,
                Finish = parsedFinish,
                Reason = $"The description exceeds {PasteLimits.MaxDescriptionLength} characters.",
                Warnings = warnings,
                IsIncluded = false,
            };
        }

        if (parsedStart is not null && parsedFinish is not null && parsedStart > parsedFinish)
        {
            previewReasons.Add("Start is after Finish on a row.");
            return new PasteDraftRow
            {
                InputLineNumber = line.InputLineNumber,
                Kind = PasteRowKind.Invalid,
                ActivityId = activityId,
                Description = description,
                Start = parsedStart,
                Finish = parsedFinish,
                Reason = "Start is after Finish.",
                Warnings = warnings,
                IsIncluded = false,
            };
        }

        if (PasteRowClassifier.IsStartOnlyMarkerWarning(parsedStart, parsedFinish, startActual, finishActual))
        {
            warnings.Add("An actual marker appears on Start only.");
        }

        GanttEntityType type = PasteRowClassifier.Classify(
            parsedStart, parsedFinish, startActual, finishActual);
        if (options.TypeOverrides.TryGetValue(line.InputLineNumber, out GanttEntityType chosen))
        {
            type = chosen;
        }

        string displayName = EntityTypeCatalog.GetDefinition(type)?.DisplayName ?? string.Empty;

        return new PasteDraftRow
        {
            InputLineNumber = line.InputLineNumber,
            Kind = PasteRowKind.Data,
            ActivityId = activityId,
            Description = description,
            Start = parsedStart,
            Finish = parsedFinish,
            Type = type,
            TypeDisplayName = displayName,
            Warnings = warnings,
            IsIncluded = true,
        };
    }

    private static PasteDraftRow StructuralRow(
        ScannedLine line,
        PasteRowKind kind,
        bool included,
        string? warning = null)
    {
        return new PasteDraftRow
        {
            InputLineNumber = line.InputLineNumber,
            Kind = kind,
            Type = GanttEntityType.Spacer,
            TypeDisplayName = EntityTypeCatalog.GetDefinition(GanttEntityType.Spacer)?.DisplayName
                ?? "Spacer",
            Warnings = warning is null ? [] : [warning],
            Reason = included ? null : "Line ignored.",
            IsIncluded = included,
        };
    }

    private static void ApplyValidation(List<PasteDraftRow> rows)
    {
        List<int> indices = [];
        List<GanttRowDto> dtos = [];

        for (int i = 0; i < rows.Count; i++)
        {
            PasteDraftRow row = rows[i];
            if (!row.IsIncluded
                || row.Kind is PasteRowKind.Malformed or PasteRowKind.Invalid
                    or PasteRowKind.Preamble or PasteRowKind.Header)
            {
                continue;
            }

            indices.Add(i);
            dtos.Add(BuildDto(row, dtos.Count + 1));
        }

        GanttValidationOutcome outcome = GanttRowValidator.Validate(dtos);
        Dictionary<int, string> errors = [];
        foreach (GanttValidationIssue issue in outcome.Issues)
        {
            if (issue.Severity == GanttValidationSeverity.Error)
            {
                _ = errors.TryAdd(issue.RowNumber, issue.Message);
            }
        }

        for (int i = 0; i < indices.Count; i++)
        {
            int rowIndex = indices[i];
            bool valid = !errors.ContainsKey(i + 1);
            rows[rowIndex] = rows[rowIndex] with
            {
                IsValid = valid,
                Reason = valid ? rows[rowIndex].Reason : errors[i + 1],
                Dto = valid ? dtos[i] : null,
            };
        }
    }

    private static GanttRowDto BuildDto(PasteDraftRow row, int rowNumber)
    {
        GanttEntityType type = row.Kind is PasteRowKind.Blank or PasteRowKind.Footer
            or PasteRowKind.Wbs && row.Type == GanttEntityType.Spacer
            ? GanttEntityType.Spacer
            : row.Type;
        GanttRowId id = GanttRowId.New();
        IReadOnlyList<object?> scaffold = GanttRowDefaults.Build(type, () => id);
        string? styleKey = null;

        IReadOnlyList<GanttTableColumn> columns = GanttTableSchema.Default.Columns;
        for (int i = 0; i < columns.Count; i++)
        {
            if (string.Equals(columns[i].Name, "StyleKey", StringComparison.Ordinal))
            {
                styleKey = scaffold[i] as string;
                break;
            }
        }

        string? description = string.IsNullOrEmpty(row.Description) ? null : row.Description;

        return new GanttRowDto(
            rowNumber,
            id.Value,
            laneId: null,
            stackIndex: null,
            typeText: EntityTypeCatalog.GetDefinition(type)?.DisplayName ?? row.TypeDisplayName,
            description: description,
            start: row.Start,
            finish: row.Finish,
            parentId: null,
            styleKey: styleKey,
            labelPositionText: null,
            fillColourText: null,
            strokeColourText: null,
            visible: null,
            sortOrder: null,
            dateLabelPositionText: null,
            activityId: row.ActivityId);
    }

    private static PasteParseResult Finish(
        PasteProfile profile,
        PasteDelimiter delimiter,
        List<PasteDraftRow> rows,
        PasteRefusalKind? refusal,
        string? refusalMessage,
        List<string> previewReasons,
        bool highConfidence = false)
    {
        PasteParseSummary summary = new(
            rows.Count,
            rows.Count(row => row.Kind == PasteRowKind.Preamble),
            rows.Count(row => row.Kind == PasteRowKind.Header),
            rows.Count(row => row.Kind is PasteRowKind.Data or PasteRowKind.Invalid),
            rows.Count(row => row.Kind == PasteRowKind.Blank),
            rows.Count(row => row.Kind == PasteRowKind.Footer),
            rows.Count(row => row.Kind == PasteRowKind.Wbs),
            rows.Count(row => row.Kind == PasteRowKind.Malformed),
            rows.Count(row => row.Kind == PasteRowKind.Invalid
                || (row.Kind == PasteRowKind.Data && !row.IsValid)),
            rows.Count(row => row.IsIncluded && row.IsValid));

        return new PasteParseResult
        {
            Profile = profile,
            Delimiter = delimiter,
            Rows = rows,
            Summary = summary,
            Refusal = refusal,
            RefusalMessage = refusalMessage,
            IsHighConfidence = highConfidence,
            PreviewReasons = previewReasons,
        };
    }

    private static PasteParseResult Refuse(
        PasteRefusalKind kind,
        string message,
        PasteProfile profile = PasteProfile.Generic,
        PasteDelimiter? delimiter = null)
    {
        return new PasteParseResult
        {
            Profile = profile,
            Delimiter = delimiter,
            Rows = [],
            Summary = new PasteParseSummary(0, 0, 0, 0, 0, 0, 0, 0, 0, 0),
            Refusal = kind,
            RefusalMessage = message,
            IsHighConfidence = false,
            PreviewReasons = [message],
        };
    }

    private static int FirstNonBlankLine(IReadOnlyList<ScannedLine> lines)
    {
        for (int i = 0; i < lines.Count; i++)
        {
            if (!PasteTableShape.IsAllEmpty(lines[i].Fields))
            {
                return i;
            }
        }

        return 0;
    }

    private sealed record Candidate(
        PasteDelimiter Delimiter,
        IReadOnlyList<ScannedLine> Lines,
        int Width,
        bool Consistent,
        int CountedLines);

    private sealed record RoleMap(
        int? ActivityId,
        int? Description,
        int? Start,
        int? Finish,
        int? Wbs,
        int? ActivityType);
}
