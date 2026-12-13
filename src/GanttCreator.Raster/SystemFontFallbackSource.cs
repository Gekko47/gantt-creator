using SkiaSharp;

namespace GanttCreator.Raster;

/// <summary>
/// The reported-substitution fallback resolver (ADR-0070 D3 amendment,
/// 2026-12-13): when the pinned Aptos faces cannot be resolved at all, the
/// export draws with the Arial faces from the Windows Fonts folder instead of
/// refusing the whole export (owner ruling 2026-11-23). Faces are loaded by
/// explicit file path and their family identity is verified from the loaded
/// typeface; the system font manager is never consulted, so no silent
/// substitution can occur. The substitution itself is reported by the export
/// gate, and the determinism identity records the Arial face actually drawn.
/// </summary>
/// <param name="windowsFontsRoot">
/// The Windows Fonts root; null or blank selects <c>%WINDIR%\Fonts</c>.
/// </param>
public sealed class SystemFontFallbackSource(string? windowsFontsRoot = null) : IDisposable
{
    /// <summary>The fallback family name every resolved face must report.</summary>
    public const string FamilyName = "Arial";

    private const string _regularFileName = "arial.ttf";
    private const string _boldFileName = "arialbd.ttf";

    private readonly Lock _gate = new();
    private readonly Dictionary<bool, PinnedFontResolution> _cache = [];
    private bool _disposed;

    /// <summary>Gets the process-wide default source over the Windows Fonts folder.</summary>
    public static SystemFontFallbackSource Default { get; } = new();

    /// <summary>Gets the Windows Fonts root this source resolves from.</summary>
    public string WindowsFontsRoot { get; } = string.IsNullOrWhiteSpace(windowsFontsRoot)
        ? Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Windows), "Fonts")
        : windowsFontsRoot;

    /// <summary>
    /// Resolves the Arial face for one weight, verifying the loaded family.
    /// </summary>
    /// <param name="bold">Whether the bold face is needed.</param>
    /// <returns>The resolution outcome; a refusal never throws.</returns>
    /// <exception cref="ObjectDisposedException">Thrown when this source has been disposed.</exception>
    public PinnedFontResolution Resolve(bool bold)
    {
        lock (_gate)
        {
            ObjectDisposedException.ThrowIf(_disposed, this);

            if (_cache.TryGetValue(bold, out PinnedFontResolution? cached))
            {
                return cached;
            }

            string path = Path.Combine(WindowsFontsRoot, bold ? _boldFileName : _regularFileName);
            if (!File.Exists(path))
            {
                return PinnedFontResolution.Refused(
                    PinnedFontRefusal.FontFileMissing,
                    observed: null,
                    [path]);
            }

            SKTypeface? typeface = null;
            try
            {
                typeface = SKTypeface.FromFile(path);
                if (typeface is null)
                {
                    return PinnedFontResolution.Refused(
                        PinnedFontRefusal.LoadFailed,
                        observed: null,
                        [path]);
                }

                PinnedFontObservation observed = PinnedFontSource.Observe(typeface, path);
                if (!string.Equals(observed.Family, FamilyName, StringComparison.OrdinalIgnoreCase))
                {
                    return PinnedFontResolution.Refused(
                        PinnedFontRefusal.FamilyMismatch,
                        observed,
                        [path]);
                }

                PinnedFontResolution resolution = PinnedFontResolution.Resolved(typeface, observed);
                _cache[bold] = resolution;

                // Ownership moves to the cache; the finally must not dispose it.
                typeface = null;
                return resolution;
            }
            finally
            {
                typeface?.Dispose();
            }
        }
    }

    /// <inheritdoc />
    public void Dispose()
    {
        lock (_gate)
        {
            if (_disposed)
            {
                return;
            }

            _disposed = true;
            foreach (PinnedFontResolution resolution in _cache.Values)
            {
                resolution.Typeface?.Dispose();
            }

            _cache.Clear();
        }

        GC.SuppressFinalize(this);
    }
}
