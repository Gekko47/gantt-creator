namespace GanttCreator.Core.Paste;

/// <summary>
/// Header aliases, metadata and footer tokens, WBS-code detection, column-wide trimming
/// and description normalisation. One authority for every rule the parser applies.
/// </summary>
internal static class PasteTableShape
{
    internal static bool IsAllEmpty(IReadOnlyList<string> fields)
    {
        foreach (string field in fields)
        {
            if (!string.IsNullOrWhiteSpace(field))
            {
                return false;
            }
        }

        return true;
    }

    internal static IReadOnlyList<ScannedLine> TrimColumns(IReadOnlyList<ScannedLine> lines)
    {
        if (lines.Count == 0)
        {
            return lines;
        }

        int width = 0;
        foreach (ScannedLine line in lines)
        {
            width = Math.Max(width, line.Fields.Length);
        }

        int first = -1;
        int last = -1;
        for (int column = 0; column < width; column++)
        {
            if (ColumnHasValue(lines, column))
            {
                if (first < 0)
                {
                    first = column;
                }

                last = column;
            }
        }

        if (first < 0)
        {
            return lines;
        }

        List<ScannedLine> trimmed = new(lines.Count);
        foreach (ScannedLine line in lines)
        {
            string[] fields = new string[last - first + 1];
            for (int column = first; column <= last; column++)
            {
                fields[column - first] =
                    column < line.Fields.Length ? line.Fields[column] : string.Empty;
            }

            trimmed.Add(new ScannedLine(line.InputLineNumber, fields));
        }

        return trimmed;
    }

    /// <summary>
    /// Reads a header row the way an import wizard does: labels are matched against the alias
    /// table, an unrecognised label becomes an ignored column instead of invalidating the row,
    /// and a row holding a date is data rather than a header.
    /// </summary>
    internal static bool TryReadHeader(string[] fields, out PasteColumnRole[] roles)
    {
        roles = new PasteColumnRole[fields.Length];
        int mapped = 0;

        for (int i = 0; i < fields.Length; i++)
        {
            if (string.IsNullOrWhiteSpace(fields[i]))
            {
                roles[i] = PasteColumnRole.Ignore;
                continue;
            }

            if (LooksLikeDate(fields[i]))
            {
                return false;
            }

            if (!TryMapRole(NormalizeToken(fields[i]), out PasteColumnRole role))
            {
                roles[i] = PasteColumnRole.Ignore;
                continue;
            }

            roles[i] = role;
            mapped++;
        }

        return mapped >= 2;
    }

    internal static bool TryMapRole(string token, out PasteColumnRole role)
    {
        switch (LabelKey(token))
        {
            case "ACTIVITY ID":
            case "ACTIVITYID":
                role = PasteColumnRole.ActivityId;
                return true;
            case "ID":
                role = PasteColumnRole.ActivityId;
                return true;
            case "DESCRIPTION":
            case "ACTIVITY NAME":
            case "ACTIVITYNAME":
            case "NAME":
            case "ACTIVITY":
            case "TASK":
            case "TASK NAME":
            case "TASKNAME":
                role = PasteColumnRole.Description;
                return true;
            case "START":
            case "START DATE":
            case "STARTDATE":
                role = PasteColumnRole.Start;
                return true;
            case "FINISH":
            case "FINISH DATE":
            case "FINISHDATE":
            case "END":
            case "END DATE":
            case "ENDDATE":
                role = PasteColumnRole.Finish;
                return true;
            case "PLANNED START":
            case "PLANNEDSTART":
            case "PLANNED START DATE":
            case "PLANNEDSTARTDATE":
                role = PasteColumnRole.PlannedStart;
                return true;
            case "PLANNED FINISH":
            case "PLANNEDFINISH":
            case "PLANNED FINISH DATE":
            case "PLANNEDFINISHDATE":
                role = PasteColumnRole.PlannedFinish;
                return true;
            case "ACTUAL START":
            case "ACTUALSTART":
            case "ACTUAL START DATE":
            case "ACTUALSTARTDATE":
                role = PasteColumnRole.ActualStart;
                return true;
            case "ACTUAL FINISH":
            case "ACTUALFINISH":
            case "ACTUAL FINISH DATE":
            case "ACTUALFINISHDATE":
                role = PasteColumnRole.ActualFinish;
                return true;
            case "WBS":
            case "WBS CODE":
            case "WBSCODE":
                role = PasteColumnRole.Wbs;
                return true;
            case "ACTIVITY TYPE":
            case "ACTIVITYTYPE":
            case "ACTIVITY TYPE NAME":
            case "ACTIVITYTYPENAME":
            case "MILESTONE":
                role = PasteColumnRole.ActivityType;
                return true;
            case "EARLY START":
            case "EARLYSTART":
                role = PasteColumnRole.EarlyStart;
                return true;
            case "LATE START":
            case "LATESTART":
                role = PasteColumnRole.LateStart;
                return true;
            case "EARLY FINISH":
            case "EARLYFINISH":
                role = PasteColumnRole.EarlyFinish;
                return true;
            case "LATE FINISH":
            case "LATEFINISH":
                role = PasteColumnRole.LateFinish;
                return true;
            default:
                role = PasteColumnRole.Ignore;
                return false;
        }
    }

    internal static bool IsBareIdHeader(string text) =>
        string.Equals(NormalizeToken(text), "ID", StringComparison.Ordinal);

    internal static bool IsMetadataLine(IReadOnlyList<string> fields) =>
        MatchesFirstToken(
            fields,
            ["PROJECT", "REPORT", "DATE", "PAGE", "FILTER", "GENERATED", "PRINTED", "USER"]);

    internal static bool IsWbsCode(string? text)
    {
        if (string.IsNullOrWhiteSpace(text))
        {
            return false;
        }

        string value = text.Trim();
        if (!value.Contains('.', StringComparison.Ordinal))
        {
            return false;
        }

        bool sawDot = false;
        bool segmentHasLetterOrDigit = false;
        foreach (char character in value)
        {
            if (character == '.')
            {
                if (!segmentHasLetterOrDigit)
                {
                    return false;
                }

                sawDot = true;
                segmentHasLetterOrDigit = false;
            }
            else if (char.IsLetterOrDigit(character))
            {
                segmentHasLetterOrDigit = true;
            }
            else
            {
                return false;
            }
        }

        return sawDot && segmentHasLetterOrDigit;
    }

    internal static bool IsWbsActivityType(string? text)
    {
        string token = NormalizeToken(text);
        return token.Contains("SUMMARY", StringComparison.Ordinal)
            || token.Contains("WBS", StringComparison.Ordinal)
            || token.Contains("HAMMOCK", StringComparison.Ordinal);
    }

    internal static string NormalizeToken(string? text)
    {
        if (string.IsNullOrWhiteSpace(text))
        {
            return string.Empty;
        }

        string collapsed = CollapseWhitespace(text.Replace('\u00A0', ' '));
        string trimmed = collapsed.TrimEnd(':').Trim();
        return trimmed.ToUpperInvariant();
    }

    internal static string NormalizeDescription(string? text) =>
        string.IsNullOrWhiteSpace(text)
            ? string.Empty
            : CollapseWhitespace(text.Replace('\u00A0', ' ')).Trim();

    internal static bool LooksLikeDate(string text) =>
        PasteDateParser.Parse(text, PasteDateGrouping.DayFirst, groupingIsExplicit: true).Succeeded;

    /// <summary>
    /// Strips the decoration export tools add to a label — <c>Start *</c>,
    /// <c>Start (required)</c>, <c>Finish [h]</c>, a trailing colon, dot or hash — so the alias
    /// switch sees the bare label.
    /// </summary>
    private static string LabelKey(string token)
    {
        string key = token;
        if (key.Length > 2 && (key.EndsWith(')') || key.EndsWith(']')))
        {
            int open = key.LastIndexOfAny(['(', '[']);
            if (open > 0)
            {
                key = key[..open].TrimEnd();
            }
        }

        return key.TrimEnd('*', ':', '.', '#', ' ');
    }

    private static string CollapseWhitespace(string text)
    {
        string[] parts = text.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries);
        return string.Join(' ', parts);
    }

    private static bool ColumnHasValue(IReadOnlyList<ScannedLine> lines, int column)
    {
        foreach (ScannedLine line in lines)
        {
            if (column < line.Fields.Length && !string.IsNullOrWhiteSpace(line.Fields[column]))
            {
                return true;
            }
        }

        return false;
    }

    private static bool MatchesFirstToken(IReadOnlyList<string> fields, string[] tokens)
    {
        foreach (string field in fields)
        {
            if (string.IsNullOrWhiteSpace(field))
            {
                continue;
            }

            string token = NormalizeToken(field);
            foreach (string candidate in tokens)
            {
                if (token.Equals(candidate, StringComparison.Ordinal)
                    || token.StartsWith(candidate + ":", StringComparison.Ordinal)
                    || token.StartsWith(candidate + " ", StringComparison.Ordinal))
                {
                    return true;
                }
            }

            return false;
        }

        return false;
    }
}
