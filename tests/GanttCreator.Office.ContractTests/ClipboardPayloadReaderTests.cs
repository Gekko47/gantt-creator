using System.Globalization;
using System.Text;

namespace GanttCreator.Office.ContractTests;

public sealed class ClipboardPayloadReaderTests
{
    private const string FragmentStart = "<!--StartFragment-->";
    private const string FragmentEnd = "<!--EndFragment-->";

    [Fact]
    public void A_valid_utf8_fragment_is_extracted()
    {
        byte[] payload = BuildHtmlPayload("<table><tr><td>Design</td></tr></table>");

        Assert.True(ClipboardHtmlPayload.TryExtractFragment(payload, out string fragment, out string? failure));
        Assert.Null(failure);
        Assert.Contains("Design", fragment, StringComparison.Ordinal);
    }

    [Fact]
    public void Minus_one_html_offsets_fall_back_to_the_fragment()
    {
        byte[] payload = BuildHtmlPayload(
            "<table><tr><td>Design</td></tr></table>",
            minusOneHtml: true);

        Assert.True(ClipboardHtmlPayload.TryExtractFragment(payload, out string fragment, out _));
        Assert.Contains("Design", fragment, StringComparison.Ordinal);
    }

    [Fact]
    public void A_crlf_header_is_accepted()
    {
        byte[] payload = BuildHtmlPayload(
            "<table><tr><td>Design</td></tr></table>",
            crlf: true);

        Assert.True(ClipboardHtmlPayload.TryExtractFragment(payload, out _, out _));
    }

    [Fact]
    public void A_missing_header_is_refused()
    {
        byte[] payload = Encoding.UTF8.GetBytes("<html><body>Design</body></html>");

        Assert.False(ClipboardHtmlPayload.TryExtractFragment(payload, out _, out string? failure));
        Assert.Equal("html-header-missing", failure);
    }

    [Fact]
    public void A_truncated_fragment_offset_is_refused()
    {
        byte[] payload = BuildHtmlPayload("<table><tr><td>Design</td></tr></table>");
        byte[] truncated = payload[..(payload.Length / 2)];

        Assert.False(ClipboardHtmlPayload.TryExtractFragment(truncated, out _, out string? failure));
        Assert.Equal("html-fragment-invalid", failure);
    }

    [Fact]
    public void Read_payload_decodes_unicode_text()
    {
        ScriptedPayloadReader reader = new()
        {
            TextBytes = Encoding.Unicode.GetBytes("Description\tStart\tFinish\nDesign\t2024-01-01\t2024-01-05\0"),
        };

        ClipboardPayloadRead read = reader.ReadPayload();

        Assert.True(read.Succeeded, read.Failure);
        Assert.NotNull(read.Text);
        Assert.StartsWith("Description\tStart\tFinish", read.Text, StringComparison.Ordinal);
        Assert.DoesNotContain('\0', read.Text);
    }

    [Fact]
    public void Read_payload_returns_html_when_text_is_absent()
    {
        ScriptedPayloadReader reader = new()
        {
            HtmlBytes = BuildHtmlPayload("<table><tr><td>Design</td></tr></table>"),
        };

        ClipboardPayloadRead read = reader.ReadPayload();

        Assert.True(read.Succeeded, read.Failure);
        Assert.Null(read.Text);
        Assert.Contains("Design", read.Html, StringComparison.Ordinal);
    }

    [Fact]
    public void Read_payload_reports_an_empty_clipboard()
    {
        ScriptedPayloadReader reader = new();

        ClipboardPayloadRead read = reader.ReadPayload();

        Assert.False(read.Succeeded);
        Assert.Equal("clipboard-empty", read.Failure);
    }

    [Fact]
    public void Read_payload_distinguishes_formats_with_no_text()
    {
        ScriptedPayloadReader reader = new() { Formats = 1 };

        ClipboardPayloadRead read = reader.ReadPayload();

        Assert.False(read.Succeeded);
        Assert.Equal("clipboard-no-text-formats", read.Failure);
    }

    [Fact]
    public void Read_payload_names_the_format_when_the_host_returns_no_handle()
    {
        ZeroHandleReader reader = new();

        ClipboardPayloadRead read = reader.ReadPayload();

        Assert.False(read.Succeeded);
        Assert.Equal("clipboard-format-unavailable:0x000D", read.Failure);
    }

    [Fact]
    public void Read_payload_reports_a_busy_clipboard()
    {
        ScriptedPayloadReader reader = new() { Open = false, Error = 5, Deadline = TimeSpan.Zero };

        ClipboardPayloadRead read = reader.ReadPayload();

        Assert.False(read.Succeeded);
        Assert.Equal("clipboard-unavailable:0x00000005", read.Failure);
    }

    private static byte[] BuildHtmlPayload(
        string fragment,
        bool minusOneHtml = false,
        bool crlf = false)
    {
        string newline = crlf ? "\r\n" : "\n";
        string shellStart = "<html><body>" + FragmentStart;
        string shellEnd = FragmentEnd + "</body></html>";
        string content = shellStart + fragment + shellEnd;

        int startHtml = 0;
        int endHtml = 0;
        int startFragment = 0;
        int endFragment = 0;
        string header = string.Empty;

        for (int i = 0; i < 6; i++)
        {
            string startHtmlText = minusOneHtml
                ? "-1"
                : startHtml.ToString(CultureInfo.InvariantCulture);
            string endHtmlText = minusOneHtml
                ? "-1"
                : endHtml.ToString(CultureInfo.InvariantCulture);
            header =
                $"Version:0.9{newline}"
                + $"StartHTML:{startHtmlText}{newline}"
                + $"EndHTML:{endHtmlText}{newline}"
                + $"StartFragment:{startFragment}{newline}"
                + $"EndFragment:{endFragment}{newline}";

            int headerBytes = Encoding.UTF8.GetByteCount(header);
            startHtml = headerBytes;
            endHtml = headerBytes + Encoding.UTF8.GetByteCount(content);
            startFragment = headerBytes + Encoding.UTF8.GetByteCount(shellStart);
            endFragment = startFragment + Encoding.UTF8.GetByteCount(fragment);
        }

        return Encoding.UTF8.GetBytes(header + content);
    }

    private sealed class ScriptedPayloadReader : WindowsClipboardFormatReader
    {
        public bool Open { get; init; } = true;

        public int Error { get; init; }

        public TimeSpan Deadline { get; init; } = TimeSpan.Zero;

        public byte[]? TextBytes { get; init; }

        public byte[]? HtmlBytes { get; init; }

        public int Formats { get; init; }

        internal override TimeSpan OpenRetryDeadline => Deadline;

        internal override TimeSpan OpenRetryInterval => TimeSpan.FromMilliseconds(1);

        internal override bool TryOpenClipboard() => Open;

        internal override bool CloseClipboardHandle() => true;

        internal override int ReadLastPInvokeError() => Error;

        internal override uint RegisterFormat(string name) => 0xC001;

        internal override int CountFormats() => Formats;

        internal override byte[]? ReadFormatBytes(uint format, out string? failure)
        {
            failure = null;
            return format == 13 ? TextBytes : HtmlBytes;
        }
    }

    private sealed class ZeroHandleReader : WindowsClipboardFormatReader
    {
        internal override bool TryOpenClipboard() => true;

        internal override bool CloseClipboardHandle() => true;

        internal override uint RegisterFormat(string name) => 0xC001;

        internal override int CountFormats() => 2;

        internal override IntPtr GetClipboardDataHandle(uint format) => IntPtr.Zero;
    }
}
