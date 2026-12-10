using System.Reflection;
using GanttCreator.Core;

namespace GanttCreator.AddIn.Tests;

/// <summary>
/// The R9.5 accessibility contract for the command boundary's error and confirmation surfaces:
/// the caption, heading, body and button set a screen reader announces, the ADR-0042 opt-out
/// wording, and the MessageBox fallbacks a failed TaskDialog degrades to.
/// </summary>
/// <remarks>
/// <para>
/// The page builders are the host-free seam. <c>Show</c> and <c>Confirm</c> block on a real
/// TaskDialog, so the facts here assert everything they hand to it rather than showing a dialog.
/// </para>
/// <para>
/// <c>CommandErrorDialog</c> holds three user-facing <c>private const string</c> fields. OD3
/// option (a) records them as the intended contract, not a resource migration; the reflection
/// pin fails if one is renamed, removed, or joined by a fourth private string constant without
/// the inventory being updated. The MessageBox fallbacks have no host-free seam, so the last
/// fact pins their call sites in <c>CommandBoundary.Dialog.cs</c>; the live walkthrough records
/// the observed fallback behaviour on the host.
/// </para>
/// <para>
/// No row claims a resource backing beyond the RibbonX document.
/// </para>
/// </remarks>
public sealed class ErrorSurfaceAccessibilityTests
{
    /// <summary>The shared error-dialog caption.</summary>
    private const string ErrorCaption = "Gantt Creator";

    /// <summary>The shared error-dialog main instruction.</summary>
    private const string ErrorHeading = "Gantt Creator could not complete the last action";

    /// <summary>The ADR-0042 verification-checkbox wording.</summary>
    private const string DontAskAgainText = "Don't ask again this session";

    /// <summary>The three private const field names the inventory records.</summary>
    private static readonly string[] ConstantFieldNames =
    [
        "_dontAskAgainText",
        "_mainInstruction",
        "_title",
    ];

    /// <summary>
    /// Every user-facing error surface and its recorded backing. The three constants are
    /// intentional C# literals under OD3 option (a); the translated message and the Core
    /// heading are named separately so no surface is claimed resource-backed.
    /// </summary>
    private static readonly ErrorSurfaceEntry[] Inventory =
    [
        new(
            "CommandErrorDialog._title",
            AccessibilityStringBacking.CSharpConstant,
            "error and confirmation caption"),
        new(
            "CommandErrorDialog._mainInstruction",
            AccessibilityStringBacking.CSharpConstant,
            "error heading"),
        new(
            "CommandErrorDialog._dontAskAgainText",
            AccessibilityStringBacking.CSharpConstant,
            "verification-checkbox text"),
        new(
            "CommandErrorDialog.CreatePage.message",
            AccessibilityStringBacking.TranslatedMessage,
            "error body"),
        new(
            "DestructiveCommandPolicy.ConfirmationMainInstruction",
            AccessibilityStringBacking.CoreMessage,
            "confirmation heading"),
        new(
            "WarningsPanelForm",
            AccessibilityStringBacking.CSharpLiteral,
            "form text, column headers, empty-state text, Close button"),
        new(
            "TaskDialogApi",
            AccessibilityStringBacking.CSharpLiteral,
            "caption, heading, body, log link, Close button"),
    ];

    /// <summary>The OK fallback call site, with the shared caption and button set.</summary>
    private const string OkFallback =
        "MessageBox.Show(message,_title,MessageBoxButtons.OK,MessageBoxIcon.Error)";

    /// <summary>The Yes/No fallback call site, with the shared caption and button set.</summary>
    private const string YesNoFallback =
        "MessageBox.Show(message,_title,MessageBoxButtons.YesNo,MessageBoxIcon.Question)==DialogResult.Yes";

    [Fact]
    public void The_error_page_has_caption_heading_text_and_one_ok_button()
    {
        TaskDialogPage page = CommandErrorDialog.CreatePage("The chart could not be refreshed.");

        Assert.Equal(ErrorCaption, page.Caption);
        Assert.Equal(ErrorHeading, page.Heading);
        Assert.Equal("The chart could not be refreshed.", page.Text);
        Assert.Same(TaskDialogIcon.Error, page.Icon);
        TaskDialogButton only = Assert.Single(page.Buttons);
        Assert.Equal("OK", only.Text);
    }

    [Fact]
    public void The_confirmation_page_has_yes_no_and_the_verification_text()
    {
        TaskDialogPage page = CommandErrorDialog.CreateConfirmationPage(
            "Remove row 4?",
            new ConfirmationSession());

        Assert.Equal(ErrorCaption, page.Caption);
        Assert.Equal(DestructiveCommandPolicy.ConfirmationMainInstruction, page.Heading);
        Assert.Equal("Remove row 4?", page.Text);
        Assert.Collection(
            page.Buttons,
            button => Assert.Equal("Yes", button.Text),
            button => Assert.Equal("No", button.Text));
        TaskDialogVerificationCheckBox? verification = page.Verification;
        Assert.NotNull(verification);
        Assert.Equal(DontAskAgainText, verification.Text);
    }

    [Fact]
    public void The_confirmation_page_without_a_session_has_no_verification_box()
    {
        TaskDialogPage page = CommandErrorDialog.CreateConfirmationPage("Remove row 4?");

        // WinForms materialises the page's verification control with unset text even when the
        // caller never supplies one; "no verification box" means no text for the host to show.
        TaskDialogVerificationCheckBox? verification = page.Verification;
        Assert.NotNull(verification);
        Assert.Null(verification.Text);
        Assert.NotEqual(DontAskAgainText, verification.Text);
    }

    [Fact]
    public void The_three_CommandErrorDialog_constants_are_inventoried_as_literals()
    {
        FieldInfo[] literalStrings =
        [
            .. typeof(CommandErrorDialog)
                .GetFields(BindingFlags.NonPublic | BindingFlags.Static)
                .Where(field => field.IsLiteral && field.FieldType == typeof(string)),
        ];

        Assert.Equal(
            ConstantFieldNames,
            literalStrings.Select(field => field.Name).Order(StringComparer.Ordinal));

        Dictionary<string, string> expected = new(StringComparer.Ordinal)
        {
            ["_title"] = ErrorCaption,
            ["_mainInstruction"] = ErrorHeading,
            ["_dontAskAgainText"] = DontAskAgainText,
        };

        foreach (FieldInfo field in literalStrings)
        {
            Assert.True(field.IsStatic, $"CommandErrorDialog.{field.Name} is no longer static.");
            Assert.Equal(expected[field.Name], field.GetRawConstantValue());
            Assert.Equal(
                AccessibilityStringBacking.CSharpConstant,
                InventoryFor(field.Name).Backing);
        }

        Assert.All(
            Inventory,
            entry => Assert.NotEqual(AccessibilityStringBacking.Unknown, entry.Backing));
    }

    [Fact]
    public void The_messagebox_fallbacks_preserve_the_caption_and_buttons()
    {
        string source = StripWhitespace(CommandBoundaryDialogSource());

        // Exactly two fallbacks exist: one OK/Error and one YesNo/Question. A third call with a
        // different caption or button set would pass a single "contains" check, so count first.
        Assert.Equal(2, CountOccurrences(source, "MessageBox.Show("));
        Assert.Contains(OkFallback, source, StringComparison.Ordinal);
        Assert.Contains(YesNoFallback, source, StringComparison.Ordinal);
    }

    [Fact]
    public void The_error_page_text_is_the_translated_message_only()
    {
        const string Translated = "The chart could not be refreshed. Please try again.";
        TaskDialogPage page = CommandErrorDialog.CreatePage(Translated);

        Assert.Equal(Translated, page.Text);
        Assert.DoesNotContain(page.Heading!, page.Text!, StringComparison.Ordinal);
        Assert.DoesNotContain(page.Caption!, page.Text!, StringComparison.Ordinal);
        Assert.DoesNotContain("Exception", page.Text!, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public void The_verification_text_is_the_adr_0042_wording()
    {
        // ADR-0042 D2: the checkbox is labelled "Don't ask again this session".
        FieldInfo? field = typeof(CommandErrorDialog).GetField(
            "_dontAskAgainText",
            BindingFlags.NonPublic | BindingFlags.Static);
        Assert.NotNull(field);
        Assert.Equal(DontAskAgainText, field.GetRawConstantValue());

        TaskDialogPage page = CommandErrorDialog.CreateConfirmationPage(
            "Remove row 4?",
            new ConfirmationSession());

        TaskDialogVerificationCheckBox? verification = page.Verification;
        Assert.NotNull(verification);
        Assert.Equal(field.GetRawConstantValue(), verification.Text);
    }

    /// <summary>Finds one inventory entry by its surface name.</summary>
    /// <param name="constantFieldName">The private field name without the type prefix.</param>
    /// <returns>The matching entry.</returns>
    private static ErrorSurfaceEntry InventoryFor(string constantFieldName)
    {
        string surface = "CommandErrorDialog." + constantFieldName;
        ErrorSurfaceEntry? entry = Inventory.FirstOrDefault(
            candidate => string.Equals(candidate.Surface, surface, StringComparison.Ordinal));
        Assert.NotNull(entry);
        return entry;
    }

    /// <summary>Removes every whitespace character, so a call-site pin is layout-independent.</summary>
    /// <param name="value">The source text.</param>
    /// <returns>The text with all whitespace removed.</returns>
    private static string StripWhitespace(string value) =>
        string.Concat(value.Where(character => !char.IsWhiteSpace(character)));

    /// <summary>Counts non-overlapping occurrences of a literal token.</summary>
    /// <param name="value">The text to search.</param>
    /// <param name="token">The literal token.</param>
    /// <returns>The occurrence count.</returns>
    private static int CountOccurrences(string value, string token)
    {
        int count = 0;
        int index = 0;
        while ((index = value.IndexOf(token, index, StringComparison.Ordinal)) >= 0)
        {
            count++;
            index += token.Length;
        }

        return count;
    }

    /// <summary>Reads the production error-dialog source from the repository.</summary>
    /// <returns>The file text.</returns>
    /// <exception cref="FileNotFoundException">The source file could not be located.</exception>
    private static string CommandBoundaryDialogSource()
    {
        DirectoryInfo? directory = new(AppContext.BaseDirectory);
        while (directory is not null)
        {
            string candidate = Path.Combine(
                directory.FullName,
                "src",
                "GanttCreator.AddIn",
                "CommandBoundary.Dialog.cs");
            if (File.Exists(candidate))
            {
                return File.ReadAllText(candidate);
            }

            directory = directory.Parent;
        }

        throw new FileNotFoundException(
            "Could not locate src/GanttCreator.AddIn/CommandBoundary.Dialog.cs above "
                + AppContext.BaseDirectory);
    }
}

/// <summary>One user-facing error surface and the recorded backing of its strings.</summary>
/// <param name="Surface">The type or member that owns the strings.</param>
/// <param name="Backing">Where the strings live.</param>
/// <param name="Strings">The user-facing strings the surface owns.</param>
internal sealed record ErrorSurfaceEntry(
    string Surface,
    AccessibilityStringBacking Backing,
    string Strings);
