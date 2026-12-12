namespace GanttCreator.Core.Paste;

/// <summary>
/// The single Core entry point for a pasted activity list. It infers the delimiter,
/// finds the header, detects the profile, classifies blank/footer/WBS rows, parses
/// dates, classifies activities and milestones, builds draft rows and runs draft-only
/// validation. Pure and Office-free.
/// </summary>
public static class ActivityPasteParser
{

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
        Candidate? candidate = PasteDelimiterSelection.SelectCandidate(text);
        if (candidate is null || candidate.Lines.Count == 0)
        {
            return Refuse(
                PasteRefusalKind.UnsupportedFormat,
                "The clipboard text is not a two-to-four-column table.");
        }

        IReadOnlyList<ScannedLine> lines = candidate.Lines;
        (int? headerIndex, int headerCandidates) = PasteHeaderDetection.FindHeader(lines);
        PasteColumnRole[]? headerRoles =
            headerIndex is int header ? PasteHeaderDetection.ReadRoles(lines[header].Fields) : null;

        bool hasP6HeaderSignal = headerRoles is not null && PasteHeaderDetection.HasP6HeaderSignal(headerRoles);
        bool hasMarker = PasteHeaderDetection.HasActualMarker(lines, headerIndex);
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

        RoleMap? roles = PasteRoleResolution.ResolveRoles(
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
            roles = PasteRoleResolution.RefineAgainstData(roles, lines, dataStart, effective, previewReasons);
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

            bool wbs = profile == PasteProfile.P6 && PasteRoleResolution.IsWbsRow(line.Fields, roles, profile);
            if (wbs)
            {
                rows.Add(EvaluateWbsRow(line, roles, effective, previewReasons));
                continue;
            }

            // A row is data-shaped when it carries a date. The description was required here until
            // the optional-description ruling (2026-12-04); keeping it would refuse every row of a
            // Start/Finish export, and making it the sole test would turn a description-only
            // footer line into data, so the date is the discriminator.
            bool dataShaped = PasteRoleResolution.HasAnyDate(line.Fields, roles);
            bool dataFollows = PasteRoleResolution.HasDataAtOrAfter(lines, i + 1, roles, profile);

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





    private static PasteDraftRow EvaluateWbsRow(
        ScannedLine line,
        RoleMap roles,
        PasteParseOptions options,
        List<string> previewReasons)
    {
        // "Dated" means the row carries a date, not that it is data-shaped: with the description
        // now optional, a WBS summary row carrying only text must stay a structural row.
        bool dated = PasteRoleResolution.HasAnyDate(line.Fields, roles);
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

}
