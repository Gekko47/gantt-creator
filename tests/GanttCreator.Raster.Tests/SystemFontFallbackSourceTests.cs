using Xunit;

namespace GanttCreator.Raster.Tests;

/// <summary>
/// Host-free pins for the reported-substitution fallback resolver (ADR-0070 D3
/// amendment, 2026-12-13): Arial faces load by explicit path with a verified
/// family identity; a missing or wrong-family file is a typed refusal naming
/// the searched path. Host Arial/Courier files are copied into temp roots, so
/// the tests need only the stock Windows Fonts folder.
/// </summary>
public class SystemFontFallbackSourceTests
{
    private static string? HostFontPath(string fileName)
    {
        string path = Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.Windows), "Fonts", fileName);
        return File.Exists(path) ? path : null;
    }

    [Fact]
    public void Resolve_loads_the_host_arial_face_and_verifies_its_family()
    {
        string? arial = HostFontPath("arial.ttf");
        if (arial is null)
        {
            return;
        }

        string root = Directory.CreateTempSubdirectory("gantt-fallback-").FullName;
        try
        {
            File.Copy(arial, Path.Combine(root, "arial.ttf"));
            using SystemFontFallbackSource source = new(root);

            PinnedFontResolution result = source.Resolve(bold: false);

            Assert.True(result.Succeeded);
            Assert.Equal("Arial", result.Observed!.Family);
        }
        finally
        {
            Directory.Delete(root, recursive: true);
        }
    }

    [Fact]
    public void Resolve_refuses_a_missing_face_and_names_the_searched_path()
    {
        string root = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N"));
        using SystemFontFallbackSource source = new(root);

        PinnedFontResolution result = source.Resolve(bold: true);

        Assert.False(result.Succeeded);
        Assert.Equal<PinnedFontRefusal?>(PinnedFontRefusal.FontFileMissing, result.Refusal);
        Assert.Contains(Path.Combine(root, "arialbd.ttf"), result.SearchedPaths);
    }

    [Fact]
    public void Resolve_refuses_a_file_whose_family_is_not_arial()
    {
        string? courier = HostFontPath("cour.ttf");
        if (courier is null)
        {
            return;
        }

        string root = Directory.CreateTempSubdirectory("gantt-fallback-").FullName;
        try
        {
            File.Copy(courier, Path.Combine(root, "arial.ttf"));
            using SystemFontFallbackSource source = new(root);

            PinnedFontResolution result = source.Resolve(bold: false);

            Assert.False(result.Succeeded);
            Assert.Equal<PinnedFontRefusal?>(PinnedFontRefusal.FamilyMismatch, result.Refusal);
            Assert.Contains(Path.Combine(root, "arial.ttf"), result.SearchedPaths);
        }
        finally
        {
            Directory.Delete(root, recursive: true);
        }
    }
}
