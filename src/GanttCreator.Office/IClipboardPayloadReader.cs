namespace GanttCreator.Office;

/// <summary>
/// One clipboard payload read: the plain text, the CF_HTML fragment, or a typed failure.
/// </summary>
/// <param name="Succeeded">Whether the clipboard could be opened and read.</param>
/// <param name="Text">The <c>CF_UNICODETEXT</c> payload, or <see langword="null"/>.</param>
/// <param name="Html">The validated CF_HTML fragment, or <see langword="null"/>.</param>
/// <param name="Failure">A stable diagnostic token when <paramref name="Succeeded"/> is false.</param>
public sealed record ClipboardPayloadRead(
    bool Succeeded,
    string? Text,
    string? Html,
    string? Failure)
{
    /// <summary>Builds a successful read.</summary>
    /// <param name="text">The plain-text payload.</param>
    /// <param name="html">The CF_HTML fragment.</param>
    /// <returns>The result.</returns>
    public static ClipboardPayloadRead ForSuccess(string? text, string? html) =>
        new(true, text, html, null);

    /// <summary>Builds a failed read.</summary>
    /// <param name="failure">The diagnostic token.</param>
    /// <returns>The result.</returns>
    public static ClipboardPayloadRead ForFailure(string failure) =>
        new(false, null, null, failure);

    /// <summary>Whether a successful read carried no text and no HTML.</summary>
    public bool IsEmpty =>
        Succeeded && string.IsNullOrWhiteSpace(Text) && string.IsNullOrWhiteSpace(Html);
}

/// <summary>
/// Narrow port over the clipboard payload the paste command needs: plain text first, CF_HTML
/// as the fallback. Read-only; the reader never writes or empties the clipboard.
/// </summary>
public interface IClipboardPayloadReader
{
    /// <summary>
    /// Reads the current clipboard text and HTML payloads, returning a typed failure instead
    /// of throwing when the clipboard is busy or unavailable.
    /// </summary>
    /// <returns>The payload or the typed failure.</returns>
    ClipboardPayloadRead ReadPayload();
}
