using System.Text;

namespace GanttCreator.Core.Paste;

/// <summary>One scanned physical line with its one-based input line number.</summary>
internal sealed record ScannedLine(int InputLineNumber, string[] Fields);

/// <summary>The quoted-field scan of one candidate delimiter.</summary>
internal sealed record ScanOutcome(
    IReadOnlyList<ScannedLine> Lines,
    bool UnterminatedQuote,
    bool BareQuote);

/// <summary>
/// The one quoted-field scanner shared by every delimiter. Quotes protect delimiters and
/// newlines; a doubled quote is a literal quote; a bare quote or an unterminated quote
/// marks the whole candidate as low confidence.
/// </summary>
internal static class PasteTextScanner
{
    internal static ScanOutcome Scan(string text, char delimiter)
    {
        List<ScannedLine> lines = [];
        List<string> fields = [];
        StringBuilder field = new();
        bool inQuotes = false;
        bool fieldStarted = false;
        bool justClosedQuote = false;
        bool bareQuote = false;
        int lineNumber = 1;
        int recordLine = 1;
        bool sawAnyCharacter = false;

        for (int i = 0; i < text.Length; i++)
        {
            char current = text[i];
            sawAnyCharacter = true;

            if (inQuotes)
            {
                if (current == '"')
                {
                    if (i + 1 < text.Length && text[i + 1] == '"')
                    {
                        _ = field.Append('"');
                        i++;
                    }
                    else
                    {
                        inQuotes = false;
                        justClosedQuote = true;
                    }
                }
                else if (IsNewline(current))
                {
                    ConsumeNewline(text, ref i, current);
                    _ = field.Append('\n');
                    lineNumber++;
                }
                else
                {
                    _ = field.Append(current);
                }

                continue;
            }

            if (justClosedQuote)
            {
                justClosedQuote = false;
                if (current != delimiter && !IsNewline(current))
                {
                    bareQuote = true;
                }
            }

            if (IsNewline(current))
            {
                ConsumeNewline(text, ref i, current);
                fields.Add(field.ToString());
                _ = field.Clear();
                fieldStarted = false;
                lines.Add(new ScannedLine(recordLine, [.. fields]));
                fields.Clear();
                lineNumber++;
                recordLine = lineNumber;
                continue;
            }

            if (current == delimiter)
            {
                fields.Add(field.ToString());
                _ = field.Clear();
                fieldStarted = false;
                continue;
            }

            if (current == '"')
            {
                if (field.Length == 0 && !fieldStarted)
                {
                    inQuotes = true;
                    fieldStarted = true;
                }
                else
                {
                    bareQuote = true;
                    _ = field.Append(current);
                }

                continue;
            }

            _ = field.Append(current);
            fieldStarted = true;
        }

        bool endedWithNewline = text.Length > 0 && IsNewline(text[^1]);
        if (!endedWithNewline && sawAnyCharacter)
        {
            fields.Add(field.ToString());
            lines.Add(new ScannedLine(recordLine, [.. fields]));
        }

        return new ScanOutcome(lines, inQuotes, bareQuote);
    }

    private static bool IsNewline(char value) => value is '\r' or '\n';

    private static void ConsumeNewline(string text, ref int index, char current)
    {
        if (current == '\r' && index + 1 < text.Length && text[index + 1] == '\n')
        {
            index++;
        }
    }
}
