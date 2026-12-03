using System.Text;

namespace GanttCreator.Core.Paste;

/// <summary>
/// Converts the first HTML table in a CF_HTML fragment into tab-separated text so the
/// same paste parser can read it. Pure string-in/string-out; no Office or clipboard
/// dependency, and no HTML library.
/// </summary>
public static class PasteHtmlTableConverter
{
    /// <summary>
    /// Converts the first table.
    /// </summary>
    /// <param name="html">The CF_HTML fragment.</param>
    /// <param name="tableText">The tab-separated table when the method returns <see langword="true"/>.</param>
    /// <returns><see langword="true"/> when at least one row was read.</returns>
    public static bool TryConvert(string? html, out string tableText)
    {
        tableText = string.Empty;
        if (string.IsNullOrWhiteSpace(html))
        {
            return false;
        }

        int tableStart = FindElement(html, "table", 0);
        if (tableStart < 0)
        {
            return false;
        }

        int tableEnd = html.IndexOf("</table", tableStart, StringComparison.OrdinalIgnoreCase);
        if (tableEnd < 0)
        {
            tableEnd = html.Length;
        }

        StringBuilder output = new();
        bool anyRow = false;
        int position = tableStart;

        while (position < tableEnd)
        {
            int rowStart = FindElement(html, "tr", position);
            if (rowStart < 0 || rowStart >= tableEnd)
            {
                break;
            }

            int rowContentStart = SkipTag(html, rowStart);
            int rowEnd = html.IndexOf("</tr", rowContentStart, StringComparison.OrdinalIgnoreCase);
            if (rowEnd < 0 || rowEnd > tableEnd)
            {
                rowEnd = tableEnd;
            }

            string? row = ReadRow(html, rowContentStart, rowEnd);
            if (row is not null)
            {
                if (anyRow)
                {
                    _ = output.Append('\n');
                }

                _ = output.Append(row);
                anyRow = true;
            }

            position = rowEnd;
        }

        if (!anyRow)
        {
            return false;
        }

        tableText = output.ToString();
        return true;
    }

    private static string? ReadRow(string html, int start, int end)
    {
        StringBuilder row = new();
        bool anyCell = false;
        int position = start;

        while (position < end)
        {
            int cellStart = FindCell(html, position, end);
            if (cellStart < 0)
            {
                break;
            }

            int contentStart = SkipTag(html, cellStart);
            if (contentStart < 0 || contentStart > end)
            {
                break;
            }

            int contentEnd = FindCellOrRowEnd(html, contentStart, end);
            string cell = CleanCell(html[contentStart..contentEnd]);
            if (anyCell)
            {
                _ = row.Append('\t');
            }

            _ = row.Append(cell);
            anyCell = true;
            position = contentEnd;
        }

        return anyCell ? row.ToString() : null;
    }

    private static int FindCell(string html, int start, int end)
    {
        int td = FindElement(html, "td", start);
        int th = FindElement(html, "th", start);
        int first = td < 0 ? th : th < 0 ? td : Math.Min(td, th);
        return first >= 0 && first < end ? first : -1;
    }

    private static int FindCellOrRowEnd(string html, int start, int end)
    {
        int nextCell = FindCell(html, start, end);
        int rowEnd = html.IndexOf("</tr", start, StringComparison.OrdinalIgnoreCase);
        int bound = end;

        if (nextCell >= 0 && nextCell < bound)
        {
            bound = nextCell;
        }

        if (rowEnd >= 0 && rowEnd < bound)
        {
            bound = rowEnd;
        }

        return bound;
    }

    private static int SkipTag(string html, int tagStart)
    {
        int close = html.IndexOf('>', tagStart);
        return close < 0 ? html.Length : close + 1;
    }

    private static int FindElement(string html, string name, int start)
    {
        int index = start;
        while (index < html.Length)
        {
            index = html.IndexOf("<" + name, index, StringComparison.OrdinalIgnoreCase);
            if (index < 0)
            {
                return -1;
            }

            int after = index + 1 + name.Length;
            if (after >= html.Length
                || html[after] is ' ' or '\t' or '\r' or '\n' or '>' or '/')
            {
                return index;
            }

            index = after;
        }

        return -1;
    }

    private static string CleanCell(string raw)
    {
        string withoutTags = StripTags(raw);
        string decoded = DecodeEntities(withoutTags).Replace('\u00A0', ' ');
        string[] parts = decoded.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries);
        return string.Join(' ', parts);
    }

    private static string StripTags(string raw)
    {
        StringBuilder text = new(raw.Length);
        bool insideTag = false;
        foreach (char character in raw)
        {
            if (character == '<')
            {
                insideTag = true;
            }
            else if (character == '>')
            {
                insideTag = false;
                _ = text.Append(' ');
            }
            else if (!insideTag)
            {
                _ = text.Append(character);
            }
        }

        return text.ToString();
    }

    private static string DecodeEntities(string text)
    {
        string result = text;

        string nonBreaking = string.Concat("&", "nbsp;");
        string ampersand = string.Concat("&", "amp;");
        string lessThan = string.Concat("&", "lt;");
        string greaterThan = string.Concat("&", "gt;");
        string quote = string.Concat("&", "quot;");
        string apostropheNumber = string.Concat("&", "#39;");
        string apostropheName = string.Concat("&", "apos;");

        result = result.Replace(nonBreaking, " ", StringComparison.OrdinalIgnoreCase);
        result = result.Replace(ampersand, "&", StringComparison.OrdinalIgnoreCase);
        result = result.Replace(lessThan, "<", StringComparison.OrdinalIgnoreCase);
        result = result.Replace(greaterThan, ">", StringComparison.OrdinalIgnoreCase);
        result = result.Replace(quote, "\"", StringComparison.OrdinalIgnoreCase);
        result = result.Replace(apostropheNumber, "'", StringComparison.OrdinalIgnoreCase);
        result = result.Replace(apostropheName, "'", StringComparison.OrdinalIgnoreCase);
        return result;
    }
}
