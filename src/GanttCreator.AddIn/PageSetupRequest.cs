using System.Globalization;
using GanttCreator.Core;

namespace GanttCreator.AddIn;

/// <summary>
/// Which section the Page setup form opens on (R5.27 increment 3).
/// </summary>
/// <remarks>
/// The two split primaries open the same dialog; the section only decides which
/// field receives focus, so one command and one request shape serve both.
/// </remarks>
internal enum PageSetupSection
{
    /// <summary>The output-size section (the size split primary and the Custom size row).</summary>
    Size = 0,

    /// <summary>The page-margin section (the margin split primary and the Custom margin row).</summary>
    Margin = 1,
}

/// <summary>
/// The four page-layout fields the Page setup form edits (R5.27 increment 3).
/// </summary>
/// <remarks>
/// <para>
/// The request carries settings values only; it holds no measured height and no
/// live width of its own. The measured height is a display-only fact the service
/// passes separately, because it is a measurement cache and never an input.
/// </para>
/// <para>
/// <b>Validation is the one authority.</b> <see cref="TryValidate"/> normalises the
/// request before either the dialog writes it or the service applies it, so a
/// malformed key is refused with a message instead of silently selecting a default,
/// and a finite centimetre value outside the approved band is clamped exactly as the
/// existing setters clamp it. A non-finite number is refused rather than clamped: a
/// value that is not a number cannot be a deliberate out-of-band entry.
/// </para>
/// </remarks>
/// <param name="SizeKey">The durable <see cref="SizePresets"/> key, or <c>Custom</c>.</param>
/// <param name="WidthCm">The custom width in centimetres; ignored unless the size is <c>Custom</c>.</param>
/// <param name="MarginKey">The stored <see cref="GanttPlotMargin"/> name.</param>
/// <param name="MarginCm">The custom margin in centimetres; ignored unless the margin is <c>Custom</c>.</param>
internal sealed record PageSetupRequest(
    string SizeKey,
    double WidthCm,
    string MarginKey,
    double MarginCm)
{
    /// <summary>
    /// Validates and normalises one page-setup request.
    /// </summary>
    /// <param name="request">The request to validate.</param>
    /// <param name="normalised">The normalised request on success; otherwise null.</param>
    /// <param name="message">The user-facing refusal on failure; otherwise null.</param>
    /// <returns><see langword="true"/> when the request may be applied.</returns>
    internal static bool TryValidate(
        PageSetupRequest? request,
        out PageSetupRequest? normalised,
        out string? message)
    {
        normalised = null;
        message = null;

        if (request is null)
        {
            message = "No page setup values were supplied.";
            return false;
        }

        string sizeKey = request.SizeKey?.Trim() ?? string.Empty;
        string normalisedSizeKey;
        if (string.Equals(sizeKey, SizePresets.CustomKey, StringComparison.Ordinal))
        {
            normalisedSizeKey = SizePresets.CustomKey;
        }
        else
        {
            SizePreset? preset = SizePresets.ByKey(sizeKey);
            if (preset is null)
            {
                message = string.Create(
                    CultureInfo.InvariantCulture,
                    $"Unknown page size '{request.SizeKey}'.");
                return false;
            }

            normalisedSizeKey = preset.Key;
        }

        // The width band is the same one SetSizeWidthCm uses. A non-finite value is
        // refused here; the workable-minimum clamp needs a host measurement and is
        // applied by ApplyPageSetup, not by this pure validation.
        if (!double.IsFinite(request.WidthCm))
        {
            message = "The custom width must be a number in centimetres.";
            return false;
        }

        double widthCm = CustomSizeCm.ClampWidth(request.WidthCm);

        string marginKey = request.MarginKey?.Trim() ?? string.Empty;
        if (!GanttPlotMargins.TryParse(marginKey, out GanttPlotMargin margin))
        {
            message = string.Create(
                CultureInfo.InvariantCulture,
                $"Unknown page margin '{request.MarginKey}'.");
            return false;
        }

        if (!double.IsFinite(request.MarginCm))
        {
            message = "The custom margin must be a number in centimetres.";
            return false;
        }

        double marginCm = Math.Clamp(
            request.MarginCm,
            GanttPlotMargins.MinimumCustomCm,
            GanttPlotMargins.MaximumCustomCm);

        normalised = new PageSetupRequest(
            normalisedSizeKey,
            widthCm,
            margin.ToString(),
            marginCm);
        return true;
    }
}
