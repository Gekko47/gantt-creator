using System.Globalization;
using System.Text;

namespace GanttCreator.Office;

/// <summary>
/// Validates the CF_HTML header and extracts its fragment. Offsets are UTF-8 byte offsets from
/// the start of the payload; <c>StartHTML</c>/<c>EndHTML</c> may be <c>-1</c>.
/// </summary>
internal static class ClipboardHtmlPayload
{
    internal static bool TryExtractFragment(
        byte[] payload,
        out string fragment,
        out string? failure)
    {
        fragment = string.Empty;
        failure = null;

        if (payload.Length == 0)
        {
            failure = "html-payload-empty";
            return false;
        }

        int position = 0;
        int headerEnd = 0;
        int startHtml = -1;
        int endHtml = -1;
        int startFragment = -1;
        int endFragment = -1;
        bool sawHeader = false;

        while (position < payload.Length)
        {
            int lineEnd = Array.IndexOf(payload, (byte)'\n', position);
            if (lineEnd < 0)
            {
                lineEnd = payload.Length;
            }

            string line = Encoding.ASCII
                .GetString(payload, position, lineEnd - position)
                .TrimEnd('\r');

            if (line.Length == 0)
            {
                headerEnd = Math.Min(lineEnd + 1, payload.Length);
                break;
            }

            int colon = line.IndexOf(':', StringComparison.Ordinal);
            if (colon <= 0)
            {
                headerEnd = position;
                break;
            }

            string key = line[..colon].Trim();
            string value = line[(colon + 1)..].Trim();
            if (!int.TryParse(value, NumberStyles.Integer, CultureInfo.InvariantCulture, out int parsed))
            {
                if (string.Equals(key, "Version", StringComparison.OrdinalIgnoreCase))
                {
                    position = lineEnd + 1;
                    headerEnd = position;
                    continue;
                }

                headerEnd = position;
                break;
            }

            switch (key)
            {
                case "StartHTML":
                    startHtml = parsed;
                    sawHeader = true;
                    break;
                case "EndHTML":
                    endHtml = parsed;
                    sawHeader = true;
                    break;
                case "StartFragment":
                    startFragment = parsed;
                    sawHeader = true;
                    break;
                case "EndFragment":
                    endFragment = parsed;
                    sawHeader = true;
                    break;
                default:
                    break;
            }

            position = lineEnd + 1;
            headerEnd = position;
        }

        if (!sawHeader)
        {
            failure = "html-header-missing";
            return false;
        }

        int start;
        int end;
        if (startFragment >= 0 && endFragment > startFragment)
        {
            start = startFragment;
            end = endFragment;
        }
        else if (startHtml >= 0 && endHtml > startHtml)
        {
            start = startHtml;
            end = endHtml;
        }
        else
        {
            start = headerEnd;
            end = payload.Length;
        }

        if (start < 0 || end > payload.Length || start >= end)
        {
            failure = "html-fragment-invalid";
            return false;
        }

        try
        {
            fragment = new UTF8Encoding(encoderShouldEmitUTF8Identifier: false, throwOnInvalidBytes: true)
                .GetString(payload, start, end - start);
        }
        catch (DecoderFallbackException)
        {
            failure = "html-fragment-not-utf8";
            return false;
        }

        if (string.IsNullOrWhiteSpace(fragment))
        {
            failure = "html-fragment-empty";
            return false;
        }

        return true;
    }
}
