using System.Diagnostics;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Text;

namespace GanttCreator.Office;

/// <summary>
/// Live <see cref="IClipboardFormatReader"/> over the Windows clipboard: opens, enumerates
/// and closes without writing, and resolves each format to the host's own registered name
/// (R6.6).
/// </summary>
/// <remarks>
/// <para>
/// <b>The Win32 route, not Windows Forms.</b> The Office project has no
/// <c>UseWindowsForms</c> and needs none: the <c>user32</c> surface below is exactly what the
/// R6.7 spike measured the evidence with, adds no dependency, and keeps every call behind an
/// <c>internal virtual</c> seam so contract tests drive the busy path without a real
/// clipboard. (The AddIn's Windows Forms usage is for ribbon images, a different boundary.)
/// </para>
/// <para>
/// <b>Names come from the host, not a guess.</b> Registered formats resolve through
/// <c>GetClipboardFormatNameW</c> - this is why the measured evidence names
/// <c>Excel 2007 Internal Shape</c> rather than the old "Office Drawing Shape Format"
/// candidate. <c>RegisterClipboardFormat</c> is a last-resort mapping for a name the
/// host did not report, and an unnamed format still appears by its stable id.
/// </para>
/// <para>
/// <b>Enumeration termination.</b> Once the clipboard is open, a zero from
/// <c>EnumClipboardFormats</c> is the end of the enumeration (the documented
/// <c>ERROR_SUCCESS</c> case); the reader does not add a <c>GetLastError</c> distinction the
/// measured probe did not use. A future build that exposes enumeration failure is a
/// divergence record for R10.1, not a silent change here.
/// </para>
/// <para>
/// <b>COM ownership.</b> This adapter touches no Office object at all - the clipboard is a
/// window-station resource, released by <c>CloseClipboard</c> in a <c>finally</c>.
/// </para>
/// </remarks>
public partial class WindowsClipboardFormatReader : IClipboardFormatReader, IClipboardPayloadReader
{
    /// <summary>
    /// Candidate registered format names the reader resolves to identifiers for its fallback
    /// table. The list is deliberately explicit: an unnamed registered format still appears in
    /// the snapshot by its stable id, so nothing is hidden by an incomplete list.
    /// </summary>
    internal static readonly string[] CandidateFormatNames =
    [
        "Excel 2007 Internal Shape",
        "Art::GVML ClipFormat",
        "Office Drawing Shape Format",
        "Microsoft Office Drawing Object",
        "Embed Source",
        "Embedded Object",
        "Object Descriptor",
        "Link Source",
        "EnhancedMetafile",
        "MetaFilePict",
        "PNG",
        "JFIF",
        "GIF",
        "HTML Format",
        "Rich Text Format",
    ];

    private Dictionary<uint, string>? _registeredNames;

    /// <summary>Opens the clipboard for reading. Virtual so a contract test can force the busy path.</summary>
    /// <returns><see langword="true"/> when the clipboard was opened.</returns>
    internal virtual bool TryOpenClipboard() => NativeMethods.OpenClipboard(IntPtr.Zero);

    /// <summary>
    /// How long a refused clipboard open is retried before it becomes a typed failure.
    /// </summary>
    /// <remarks>
    /// <para>
    /// <c>OpenClipboard</c> fails with <c>ERROR_ACCESS_DENIED</c> (5) while another window holds
    /// the clipboard, and the window that has just filled it — Excel, after <c>Shapes.Copy()</c>
    /// returns — can still hold it for a few milliseconds. Treating the first refusal as the
    /// answer turned a successful copy into <c>gantt.copy refused=CopyRefused</c> with
    /// <c>clipboard-unavailable:0x00000005</c> (measured live 2026-12-02, twice, on a duplicated
    /// chart). Ownership is transient, so the named condition — "the clipboard becomes openable" —
    /// is polled against this deadline instead.
    /// </para>
    /// <para>
    /// Only <c>ERROR_ACCESS_DENIED</c> is retried: any other error is the answer, and polling it
    /// would only delay the real failure by the deadline.
    /// </para>
    /// </remarks>
    internal virtual TimeSpan OpenRetryDeadline => TimeSpan.FromSeconds(2);

    /// <summary>
    /// The interval between clipboard-open attempts while the owner releases it.
    /// </summary>
    internal virtual TimeSpan OpenRetryInterval => TimeSpan.FromMilliseconds(25);

    /// <summary>Closes a clipboard opened by <see cref="TryOpenClipboard"/>.</summary>
    /// <returns>The Win32 result, ignored by the read but observable to a test seam.</returns>
    internal virtual bool CloseClipboardHandle() => NativeMethods.CloseClipboard();

    /// <summary>Enumerates the format after <paramref name="previous"/>; zero ends the enumeration.</summary>
    /// <param name="previous">The last format identifier returned, or zero to start.</param>
    /// <returns>The next format identifier, or zero.</returns>
    internal virtual uint EnumerateFormats(uint previous) => NativeMethods.EnumClipboardFormats(previous);

    /// <summary>Reads the clipboard sequence number, which changes when the content is replaced.</summary>
    /// <returns>The current sequence number.</returns>
    internal virtual uint ReadSequenceNumber() => NativeMethods.GetClipboardSequenceNumber();

    /// <summary>Reads the last P/Invoke error. Virtual so a contract test pins the failure token.</summary>
    /// <returns>The Win32 error code, or zero when none was reported.</returns>
    internal virtual int ReadLastPInvokeError() => Marshal.GetLastPInvokeError();

    /// <summary>
    /// <c>ERROR_ACCESS_DENIED</c>: the clipboard exists but another window holds it, which is the
    /// one open failure that is worth waiting out (see <see cref="OpenRetryDeadline"/>).
    /// </summary>
    private const int _errorAccessDenied = 5;

    /// <summary>Registers a format name and returns its identifier, or zero on failure.</summary>
    /// <param name="name">The format name.</param>
    /// <returns>The registered format identifier.</returns>
    internal virtual uint RegisterFormat(string name) => NativeMethods.RegisterClipboardFormat(name);

    /// <summary>
    /// Reads the host's registered name for a format identifier, or <see langword="null"/>
    /// when the format is a standard one or unnamed.
    /// </summary>
    /// <param name="id">The clipboard format identifier.</param>
    /// <returns>The registered name, or <see langword="null"/>.</returns>
    internal virtual string? ReadFormatName(uint id)
    {
        const int bufferCharacters = 256;
        IntPtr buffer = Marshal.AllocHGlobal(bufferCharacters * sizeof(char));
        try
        {
            int length = NativeMethods.GetClipboardFormatName(id, buffer, bufferCharacters);
            return length > 0 ? Marshal.PtrToStringUni(buffer, length) : null;
        }
        finally
        {
            Marshal.FreeHGlobal(buffer);
        }
    }

    /// <inheritdoc />
    public ClipboardFormatRead Read()
    {
        if (!TryOpenClipboardWithinDeadline())
        {
            return ClipboardFormatRead.ForFailure(DescribeOpenFailure(ReadLastPInvokeError()));
        }

        try
        {
            uint sequenceNumber = ReadSequenceNumber();
            List<string> formats = [];
            uint current = 0;
            while ((current = EnumerateFormats(current)) != 0)
            {
                formats.Add(DescribeFormat(current));
            }

            return ClipboardFormatRead.ForSuccess(new ClipboardFormatSnapshot(sequenceNumber, formats));
        }
        finally
        {
            _ = CloseClipboardHandle();
        }
    }

    /// <summary>The standard <c>CF_UNICODETEXT</c> format identifier.</summary>
    private const uint _cfUnicodeText = 13;

    /// <summary>Reads one clipboard format's raw bytes. Virtual so a contract test can script it.</summary>
    /// <param name="format">The clipboard format identifier.</param>
    /// <param name="failure">A stable token when the data handle cannot be read.</param>
    /// <returns>The bytes, or <see langword="null"/> when absent.</returns>
    /// <remarks>
    /// A zero handle is reported as <c>clipboard-format-unavailable:0x…</c>, never as silence.
    /// The distinction matters: a format Excel has already discarded mid-command looks exactly
    /// like "no such format" at this layer, and folding both into <c>clipboard-empty</c> told
    /// the user their clipboard was empty when it had held a copied range (live 2026-12-03).
    /// </remarks>
    internal virtual byte[]? ReadFormatBytes(uint format, out string? failure)
    {
        failure = null;
        IntPtr handle = GetClipboardDataHandle(format);
        if (handle == IntPtr.Zero)
        {
            failure = DescribeFormatUnavailable(format);
            return null;
        }

        nuint size = GetGlobalSize(handle);
        if (size is 0 or > int.MaxValue)
        {
            return null;
        }

        IntPtr pointer = LockGlobal(handle);
        if (pointer == IntPtr.Zero)
        {
            failure = "clipboard-data-unavailable";
            return null;
        }

        try
        {
            byte[] bytes = new byte[(int)size];
            Marshal.Copy(pointer, bytes, 0, bytes.Length);
            return bytes;
        }
        finally
        {
            _ = UnlockGlobal(handle);
        }
    }

    /// <summary>Gets the data handle for a format. Virtual for contract tests.</summary>
    /// <param name="format">The clipboard format identifier.</param>
    /// <returns>The handle, or zero.</returns>
    internal virtual IntPtr GetClipboardDataHandle(uint format) => NativeMethods.GetClipboardData(format);

    /// <summary>
    /// Counts the formats the open clipboard offers. Virtual so a contract test can script the
    /// empty and no-text cases without a real clipboard.
    /// </summary>
    /// <returns>The number of formats, zero when the clipboard holds none.</returns>
    internal virtual int CountFormats()
    {
        int count = 0;
        uint current = 0;
        uint next;
        while ((next = EnumerateFormats(current)) != 0)
        {
            count++;
            current = next;
        }

        return count;
    }

    /// <summary>Locks a global memory handle. Virtual for contract tests.</summary>
    /// <param name="handle">The handle.</param>
    /// <returns>The pointer, or zero.</returns>
    internal virtual IntPtr LockGlobal(IntPtr handle) => NativeMethods.GlobalLock(handle);

    /// <summary>Reads a global memory block's size. Virtual for contract tests.</summary>
    /// <param name="handle">The handle.</param>
    /// <returns>The byte size.</returns>
    internal virtual nuint GetGlobalSize(IntPtr handle) => NativeMethods.GlobalSize(handle);

    /// <summary>Unlocks a global memory handle. Virtual for contract tests.</summary>
    /// <param name="handle">The handle.</param>
    /// <returns>The Win32 result.</returns>
    internal virtual bool UnlockGlobal(IntPtr handle) => NativeMethods.GlobalUnlock(handle);

    /// <inheritdoc />
    /// <remarks>
    /// The failure token is chosen from what the clipboard actually held, not from the mere
    /// absence of a decoded string: no formats at all is <c>clipboard-empty</c>, formats but no
    /// text is <c>clipboard-no-text-formats</c>, and a format the host refused to hand over keeps
    /// its own <c>clipboard-format-unavailable:0x…</c> token. A caller can then tell "nothing was
    /// copied" from "the copy could not be read", which the single <c>clipboard-empty</c> token
    /// could not (live 2026-12-03, where a copied Excel range had already been discarded).
    /// </remarks>
    public ClipboardPayloadRead ReadPayload()
    {
        if (!TryOpenClipboardWithinDeadline())
        {
            return ClipboardPayloadRead.ForFailure(DescribeOpenFailure(ReadLastPInvokeError()));
        }

        try
        {
            int formatCount = CountFormats();
            byte[]? textBytes = ReadFormatBytes(_cfUnicodeText, out string? textFailure);
            string? text = textBytes is null ? null : DecodeUnicodeText(textBytes);

            string? html = null;
            string? htmlFailure = null;
            uint htmlFormat = RegisterFormat("HTML Format");
            if (htmlFormat != 0)
            {
                byte[]? htmlBytes = ReadFormatBytes(htmlFormat, out htmlFailure);
                if (htmlBytes is not null
                    && ClipboardHtmlPayload.TryExtractFragment(htmlBytes, out string fragment, out _))
                {
                    html = fragment;
                }
                else if (htmlBytes is not null)
                {
                    htmlFailure = "clipboard-html-unreadable";
                }
            }

            return string.IsNullOrEmpty(text) && string.IsNullOrEmpty(html)
                ? ClipboardPayloadRead.ForFailure(DescribeEmptyRead(formatCount, textFailure, htmlFailure))
                : ClipboardPayloadRead.ForSuccess(text, html);
        }
        finally
        {
            _ = CloseClipboardHandle();
        }
    }

    private static string? DecodeUnicodeText(byte[] bytes)
    {
        if (bytes.Length < 2)
        {
            return null;
        }

        string text = Encoding.Unicode.GetString(bytes);
        int terminator = text.IndexOf('\0', StringComparison.Ordinal);
        if (terminator >= 0)
        {
            text = text[..terminator];
        }

        return text.Length == 0 ? null : text;
    }

    /// <summary>
    /// Opens the clipboard, polling while another window still holds it.
    /// </summary>
    /// <returns><see langword="true"/> when the clipboard was opened.</returns>
    /// <remarks>
    /// The wait between attempts is <see cref="SpinWait"/>'s bounded wait against
    /// <see cref="OpenRetryInterval"/>, not a hand-rolled delay: the condition the loop polls is
    /// the observable one ("can the clipboard be opened"), the bound is
    /// <see cref="OpenRetryDeadline"/>, and the last Win32 error is left for the caller to report
    /// so the failure token still names it.
    /// </remarks>
    private bool TryOpenClipboardWithinDeadline()
    {
        long started = Stopwatch.GetTimestamp();
        while (true)
        {
            if (TryOpenClipboard())
            {
                return true;
            }

            // ERROR_ACCESS_DENIED is the transient ownership case; anything else is the answer.
            if (ReadLastPInvokeError() != _errorAccessDenied
                || Stopwatch.GetElapsedTime(started) >= OpenRetryDeadline)
            {
                return false;
            }

            _ = SpinWait.SpinUntil(static () => false, OpenRetryInterval);
        }
    }

    /// <summary>
    /// Resolves a format identifier to a standard name, a candidate Office name, or a stable
    /// <c>format-0x…</c> fallback.
    /// </summary>
    /// <param name="id">The clipboard format identifier.</param>
    /// <returns>A non-empty display name.</returns>
    internal string DescribeFormat(uint id)
    {
        string? standard = KnownStandardFormatName(id);
        if (standard is not null)
        {
            return standard;
        }

        // Not a standard CF_* id: prefer the host's own registered name (the contract must
        // name what Excel actually put on the clipboard), then the candidate table, then a
        // stable id-derived name so an unexpected format is still recorded.
        string? nativeName = ReadFormatName(id);
        if (!string.IsNullOrEmpty(nativeName))
        {
            return nativeName;
        }

        Dictionary<uint, string> registered = _registeredNames ??= BuildRegisteredNames();
        return registered.TryGetValue(id, out string? candidate)
            ? candidate
            : string.Create(CultureInfo.InvariantCulture, $"format-0x{id:X4}");
    }

    /// <summary>
    /// The documented <c>CF_*</c> identifier names, or <see langword="null"/> for an
    /// identifier that is not a standard format.
    /// </summary>
    /// <param name="id">The clipboard format identifier.</param>
    /// <returns>The standard name, or <see langword="null"/>.</returns>
    internal static string? KnownStandardFormatName(uint id) => id switch
    {
        1 => "CF_TEXT",
        2 => "CF_BITMAP",
        3 => "CF_METAFILEPICT",
        4 => "CF_SYLK",
        5 => "CF_DIF",
        6 => "CF_TIFF",
        7 => "CF_OEMTEXT",
        8 => "CF_DIB",
        9 => "CF_PALETTE",
        10 => "CF_PENDATA",
        11 => "CF_RIFF",
        12 => "CF_WAVE",
        13 => "CF_UNICODETEXT",
        14 => "CF_ENHMETAFILE",
        15 => "CF_HDROP",
        16 => "CF_LOCALE",
        17 => "CF_DIBV5",
        _ => null,
    };

    /// <summary>
    /// A stable diagnostic token for a failed clipboard open.
    /// </summary>
    /// <param name="win32Error">The last P/Invoke error, or zero when none was reported.</param>
    /// <returns>The token.</returns>
    internal static string DescribeOpenFailure(int win32Error) => win32Error == 0
        ? "clipboard-open-failed-without-error"
        : string.Create(CultureInfo.InvariantCulture, $"clipboard-unavailable:0x{win32Error:X8}");

    /// <summary>
    /// A stable diagnostic token for a format whose data handle the host did not return.
    /// </summary>
    /// <param name="format">The clipboard format identifier.</param>
    /// <returns>The token, naming the format so one log line identifies it.</returns>
    internal static string DescribeFormatUnavailable(uint format) =>
        string.Create(CultureInfo.InvariantCulture, $"clipboard-format-unavailable:0x{format:X4}");

    /// <summary>
    /// Names why a read that opened the clipboard produced neither text nor HTML.
    /// </summary>
    /// <param name="formatCount">The number of formats the clipboard offered.</param>
    /// <param name="textFailure">The format-specific failure from the text read, or null.</param>
    /// <param name="htmlFailure">The format-specific failure from the HTML read, or null.</param>
    /// <returns>The most specific stable token.</returns>
    internal static string DescribeEmptyRead(int formatCount, string? textFailure, string? htmlFailure) =>
        textFailure
        ?? htmlFailure
        ?? (formatCount == 0 ? "clipboard-empty" : "clipboard-no-text-formats");

    private Dictionary<uint, string> BuildRegisteredNames()
    {
        Dictionary<uint, string> names = [];
        foreach (string name in CandidateFormatNames)
        {
            uint id = RegisterFormat(name);
            if (id != 0)
            {
                _ = names.TryAdd(id, name);
            }
        }

        return names;
    }

    private static partial class NativeMethods
    {
        [LibraryImport("user32.dll", SetLastError = true)]
        [DefaultDllImportSearchPaths(DllImportSearchPath.System32)]
        [return: MarshalAs(UnmanagedType.Bool)]
        internal static partial bool OpenClipboard(IntPtr hWndNewOwner);

        [LibraryImport("user32.dll", SetLastError = true)]
        [DefaultDllImportSearchPaths(DllImportSearchPath.System32)]
        [return: MarshalAs(UnmanagedType.Bool)]
        internal static partial bool CloseClipboard();

        [LibraryImport("user32.dll", SetLastError = true)]
        [DefaultDllImportSearchPaths(DllImportSearchPath.System32)]
        internal static partial uint EnumClipboardFormats(uint format);

        [LibraryImport("user32.dll")]
        [DefaultDllImportSearchPaths(DllImportSearchPath.System32)]
        internal static partial uint GetClipboardSequenceNumber();

        [LibraryImport("user32.dll", EntryPoint = "GetClipboardFormatNameW", SetLastError = true)]
        [DefaultDllImportSearchPaths(DllImportSearchPath.System32)]
        internal static partial int GetClipboardFormatName(uint format, IntPtr lpszFormatName, int cchMaxCount);

        [LibraryImport("user32.dll", EntryPoint = "RegisterClipboardFormatW", SetLastError = true, StringMarshalling = StringMarshalling.Utf16)]
        [DefaultDllImportSearchPaths(DllImportSearchPath.System32)]
        internal static partial uint RegisterClipboardFormat(string lpszFormat);

#pragma warning disable IDE0060 // Win32 ABI signatures; LibraryImport marshals these parameters.
        [LibraryImport("user32.dll", SetLastError = true)]
        [DefaultDllImportSearchPaths(DllImportSearchPath.System32)]
        internal static partial IntPtr GetClipboardData(uint uFormat);

        [LibraryImport("kernel32.dll", SetLastError = true)]
        [DefaultDllImportSearchPaths(DllImportSearchPath.System32)]
        internal static partial IntPtr GlobalLock(IntPtr hMem);

        [LibraryImport("kernel32.dll", SetLastError = true)]
        [DefaultDllImportSearchPaths(DllImportSearchPath.System32)]
        internal static partial nuint GlobalSize(IntPtr hMem);

        [LibraryImport("kernel32.dll", SetLastError = true)]
        [DefaultDllImportSearchPaths(DllImportSearchPath.System32)]
        [return: MarshalAs(UnmanagedType.Bool)]
        internal static partial bool GlobalUnlock(IntPtr hMem);
#pragma warning restore IDE0060
    }
}
