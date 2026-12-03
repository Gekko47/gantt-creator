using System.Globalization;

namespace GanttCreator.Architecture.Tests;

/// <summary>
/// Pins the paste command's clipboard read ordering: the payload must be captured before the
/// chart sheet's protection is released, because releasing it ends Excel's copy mode and Excel
/// discards the delayed-render data it put on the clipboard. A read taken afterwards finds zero
/// formats and reports an empty clipboard (live 2026-12-03 10:39: only the attempt whose release
/// was refused reached the insert).
/// </summary>
public sealed class PasteClipboardReadOrderTests
{
    private const string _commandFile = "PasteActivitiesCommand.cs";

    [Fact]
    public void The_paste_command_reads_the_clipboard_before_it_opens_the_protection_window()
    {
        string source = File.ReadAllText(Path.Combine(
            LocateRepoRoot(), "src", "GanttCreator.AddIn", _commandFile));

        Assert.Empty(ReadOrderViolations(_commandFile, source));
    }

    [Fact]
    public void The_read_order_checker_flags_the_known_failure_shape()
    {
        const string source = """
            using IDisposable window = RefreshSheetCommand.OpenProtectionWindow(chart);
            ClipboardPayloadRead payload = new WindowsClipboardFormatReader().ReadPayload();
            """;

        List<string> violations = ReadOrderViolations(_commandFile, source);

        _ = Assert.Single(violations);
        Assert.Equal(_commandFile + ":2", violations[0]);
    }

    [Fact]
    public void The_read_order_checker_accepts_the_fixed_shape()
    {
        const string source = """
            ClipboardPayloadRead payload = new WindowsClipboardFormatReader().ReadPayload();
            using IDisposable window = RefreshSheetCommand.OpenProtectionWindow(chart);
            """;

        Assert.Empty(ReadOrderViolations(_commandFile, source));
    }

    private static List<string> ReadOrderViolations(string file, string source)
    {
        const string read = "ReadPayload()";
        const string release = "OpenProtectionWindow(";

        int readIndex = source.IndexOf(read, StringComparison.Ordinal);
        int releaseIndex = source.IndexOf(release, StringComparison.Ordinal);
        if (readIndex < 0 || releaseIndex < 0 || readIndex < releaseIndex)
        {
            return [];
        }

        int line = 1 + source.AsSpan(0, readIndex).Count('\n');
        return [string.Create(CultureInfo.InvariantCulture, $"{file}:{line}")];
    }

    private static string LocateRepoRoot()
    {
        DirectoryInfo? dir = new(
            Path.GetDirectoryName(typeof(PasteClipboardReadOrderTests).Assembly.Location)!);
        while (dir is not null)
        {
            if (File.Exists(Path.Combine(dir.FullName, "GanttCreator.slnx"))
                && Directory.Exists(Path.Combine(dir.FullName, "src")))
            {
                return dir.FullName;
            }

            dir = dir.Parent;
        }

        throw new DirectoryNotFoundException("Could not locate the repository root from the test binary.");
    }
}
