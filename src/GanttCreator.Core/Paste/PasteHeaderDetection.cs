namespace GanttCreator.Core.Paste;

/// <summary>Header detection for pasted activity lists.</summary>
internal static class PasteHeaderDetection
{
    internal static (int? Index, int Count) FindHeader(IReadOnlyList<ScannedLine> lines)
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

    internal static PasteColumnRole[] ReadRoles(string[] fields)
    {
        _ = PasteTableShape.TryReadHeader(fields, out PasteColumnRole[] roles);
        return roles;
    }

    internal static bool HasP6HeaderSignal(PasteColumnRole[] roles)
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

    internal static bool HasActualMarker(IReadOnlyList<ScannedLine> lines, int? headerIndex)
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
}
