namespace GanttCreator.Architecture.Tests;

/// <summary>
/// The two staging commands must release protection they cannot prove the add-in armed, so a copy
/// or send from a chart whose protection predates this session is not refused before it starts.
/// </summary>
/// <remarks>
/// <para>
/// ADR-0055's release window releases only protection the add-in's arming memory names for that
/// chart. Arming is forgotten when the active workbook changes while the sheet itself stays
/// protected, so a command that writes before that chart's next refresh re-armed it met a sheet it
/// could not prove was its own: live 2026-11-30 23:04:00, Copy Editable refused
/// <c>TargetProtected</c> at <c>step=resolve</c> with no window release recorded.
/// </para>
/// <para>
/// The Fix command already passes <c>releaseForeignProtection: true</c> for exactly this state, and
/// the window re-applies the protection when it closes. These facts pin the same call in the two
/// staging commands, because the failure only reproduces against a live sheet whose protection
/// outlived the arming fact.
/// </para>
/// </remarks>
public sealed class StagingCommandProtectionReleaseTests
{
    private const string _expectedCall = "OpenProtectionWindow(chart, releaseForeignProtection: true)";

    [Theory]
    [InlineData("src/GanttCreator.AddIn/CopyEditableCommand.cs")]
    [InlineData("src/GanttCreator.AddIn/SendToPowerPointCommand.cs")]
    public void A_staging_command_releases_protection_it_cannot_prove_it_owns(string relativePath)
    {
        string source = File.ReadAllText(LocateRepoFile(relativePath));

        Assert.Contains(_expectedCall, source, StringComparison.Ordinal);
    }

    /// <summary>Walks up from the test assembly to the repository root.</summary>
    /// <param name="relativePath">Repo-relative path of the file to locate.</param>
    /// <returns>The absolute path.</returns>
    private static string LocateRepoFile(string relativePath)
    {
        DirectoryInfo? directory = new(AppContext.BaseDirectory);
        while (directory is not null)
        {
            string candidate = Path.Combine(directory.FullName, relativePath);
            if (File.Exists(candidate))
            {
                return candidate;
            }

            directory = directory.Parent;
        }

        throw new FileNotFoundException(
            "Could not locate '" + relativePath + "' above " + AppContext.BaseDirectory);
    }
}
