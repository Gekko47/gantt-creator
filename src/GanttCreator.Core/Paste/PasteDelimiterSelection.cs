namespace GanttCreator.Core.Paste;

/// <summary>Delimiter candidate selection for pasted activity lists.</summary>
internal static class PasteDelimiterSelection
{
    private static readonly (PasteDelimiter Delimiter, char Separator)[] _delimiters =
    [
        (PasteDelimiter.Tab, '\t'),
        (PasteDelimiter.Comma, ','),
        (PasteDelimiter.Semicolon, ';'),
    ];

    internal static Candidate? SelectCandidate(string text)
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

    internal static int Score(Candidate candidate) =>
        (candidate.Consistent ? 1000 : 0)
        + (candidate.Width is >= 2 and <= 4 ? 100 : 0)
        + Math.Min(candidate.CountedLines, 99);

    /// <summary>
    /// Measures one candidate: <c>consistent</c> means every content line has the same column
    /// count. The two-to-four column rule is a candidate *preference*, not part of consistency,
    /// so a header-mapped five-column table can still reach the quick path.
    /// </summary>
    internal static bool TryMeasure(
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
}

internal sealed record Candidate(
    PasteDelimiter Delimiter,
    IReadOnlyList<ScannedLine> Lines,
    int Width,
    bool Consistent,
    int CountedLines);
