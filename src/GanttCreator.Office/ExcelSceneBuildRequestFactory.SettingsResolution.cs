using System.Globalization;
using GanttCreator.Core;
using GanttCreator.Core.Scene;

namespace GanttCreator.Office;

public partial class ExcelSceneBuildRequestFactory
{
    /// <summary>
    /// Resolves the inclusive plot range from the per-end modes (R5.1): each end
    /// is automatic (derived from the events, padded) or explicit (the
    /// user-supplied date). The extent is then snapped outward to whole months.
    /// </summary>
    private bool TryResolveDateRange(
        IReadOnlyList<GanttEvent> events,
        IReadOnlyDictionary<string, string> settings,
        out DateOnly plotStart,
        out DateOnly plotFinish,
        out SceneBuildRequestRefusal? refusal,
        out string? message)
    {
        plotStart = default;
        plotFinish = default;
        refusal = null;
        message = null;

        int padding = (int)ReadDouble(settings, _rangePaddingKey, 0, fallback: _defaultRangePaddingDays);
        if (padding < 0)
        {
            padding = 0;
        }

        string startModeText = ReadString(settings, _plotStartModeKey) ?? nameof(PlotRangeMode.DataRange);
        string finishModeText = ReadString(settings, _plotFinishModeKey) ?? nameof(PlotRangeMode.DataRange);
        string? startDateText = ReadString(settings, _plotStartDateKey);
        string? finishDateText = ReadString(settings, _plotFinishDateKey);

        PlotRangeOutcome range = PlotRangeResolver.TryResolve(
            events,
            startModeText,
            finishModeText,
            startDateText,
            finishDateText,
            padding,
            today: Today());
        if (!range.Succeeded)
        {
            refusal = MapRangeRefusal(range.Refusal!.Value);
            message = DescribeRangeRefusal(range.Refusal!.Value, settings);
            return false;
        }

        // The resolver returns the RAW extent: explicit ends are the exact
        // user-entered dates, DataRange ends are padded from data. Only
        // DataRange ends are month-snapped; explicit ends pass through
        // verbatim (R5.1 D2: modes never blend, explicit is never padded,
        // widened, or narrowed). Post-snap ordering check: if an auto-finish
        // snap lands before an explicit start, refuse rather than silently
        // adjust — modes never blend.
        PlotRangeMode startMode = Enum.Parse<PlotRangeMode>(startModeText);
        PlotRangeMode finishMode = Enum.Parse<PlotRangeMode>(finishModeText);

        DateOnly start = range.Start!.Value;
        DateOnly finish = range.Finish!.Value;

        if (startMode == PlotRangeMode.DataRange)
        {
            start = PlotMonthBounds.SnapToMonthStart(start);
        }

        if (finishMode == PlotRangeMode.DataRange)
        {
            finish = PlotMonthBounds.SnapToMonthEnd(finish);
        }

        // Degenerate guard: if snap moved finish on or before start, refuse
        // rather than silently adjust — modes never blend.
        if (finish.DayNumber <= start.DayNumber)
        {
            refusal = SceneBuildRequestRefusal.InvalidSetting;
            message = "The resolved plot start is after the plot finish after month-snapping. Check the configured modes and dates.";
            return false;
        }

        plotStart = start;
        plotFinish = finish;

        return true;
    }

    /// <summary>
    /// Maps a plot-range refusal onto the request-factory refusal space: the
    /// empty-data refusal keeps its existing member so its message and callers
    /// are unchanged; every mode/explicit-date refusal is an invalid setting.
    /// </summary>
    private static SceneBuildRequestRefusal MapRangeRefusal(PlotRangeRefusal refusal) =>
        refusal == PlotRangeRefusal.NoPlotRange
            ? SceneBuildRequestRefusal.NoPlotRange
            : SceneBuildRequestRefusal.InvalidSetting;

    /// <summary>
    /// Explains a plot-range refusal in the user's terms, naming the stored
    /// value that was rejected and the values the setting accepts.
    /// </summary>
    private static string DescribeRangeRefusal(
        PlotRangeRefusal refusal,
        IReadOnlyDictionary<string, string> settings) =>
        refusal switch
        {
            PlotRangeRefusal.NoPlotRange =>
                "No row carries a start date, so the chart has no date range to draw.",
            PlotRangeRefusal.NullEvents =>
                "No row carries a start date, so the chart has no date range to draw.",
            PlotRangeRefusal.UnknownMode =>
                "A plot-range mode is '"
                + FailingPlotRangeMode(settings)
                + "'. Set '"
                + _plotStartModeKey
                + "' and '"
                + _plotFinishModeKey
                + "' to '"
                + nameof(PlotRangeMode.DataRange)
                + "' or '"
                + nameof(PlotRangeMode.Explicit)
                + "'.",
            PlotRangeRefusal.MissingExplicitDate =>
                "A plot range uses Explicit mode but names no date. Enter the date in '"
                + _plotStartDateKey
                + "' and '"
                + _plotFinishDateKey
                + "' as "
                + GanttDateFormatting.DdMMMyyPattern
                + " (e.g. 10-Jan-25).",
            PlotRangeRefusal.UnparsableExplicitDate =>
                "An explicit plot date does not parse. Enter it as "
                + GanttDateFormatting.DdMMMyyPattern
                + " (e.g. 10-Jan-25).",
            PlotRangeRefusal.DefaultDates =>
                "An explicit plot date is blank. Enter the date as "
                + GanttDateFormatting.DdMMMyyPattern
                + " (e.g. 10-Jan-25).",
            PlotRangeRefusal.StartAfterFinish =>
                "The plot start is after the plot finish. Swap the two dates.",
            _ => "The plot range could not be resolved from the configured modes and dates.",
        };

    /// <summary>
    /// The plot-range mode value the resolver rejected, for the
    /// <see cref="PlotRangeRefusal.UnknownMode"/> refusal message. The
    /// resolver refuses as soon as it meets a mode it does not recognise,
    /// so the message names that value — not the valid sibling, which
    /// would send the user to edit the wrong box.
    /// </summary>
    private static string FailingPlotRangeMode(IReadOnlyDictionary<string, string> settings)
    {
        string? startModeText = ReadString(settings, _plotStartModeKey);
        string? finishModeText = ReadString(settings, _plotFinishModeKey);
        return (startModeText, finishModeText) switch
        {
            (string start, _) when !Enum.TryParse<PlotRangeMode>(start, out _) => start,
            (_, string finish) when !Enum.TryParse<PlotRangeMode>(finish, out _) => finish,
            _ => startModeText ?? finishModeText ?? string.Empty,
        };
    }

    /// <summary>
    /// Resolves the size preset, refusing an unknown key rather than defaulting.
    /// </summary>
    private static bool TryResolvePreset(
        IReadOnlyDictionary<string, string> settings,
        out SizePreset? preset,
        out SceneBuildRequestRefusal? refusal,
        out string? message)
    {
        preset = null;
        refusal = null;
        message = null;

        string key = ReadString(settings, _sizePresetKey) ?? SizePresets.Default.Key;

        if (string.Equals(key, SizePresets.CustomKey, StringComparison.Ordinal))
        {
            return TryResolveCustomPreset(settings, out preset, out refusal, out message);
        }

        preset = SizePresets.ByKey(key);
        if (preset is not null)
        {
            return true;
        }

        // NOT defaulted to A4. Substituting a preset the user did not choose would
        // render a chart at a size they never asked for, and the mismatch would only
        // show up when they printed it.
        refusal = SceneBuildRequestRefusal.UnknownSizePreset;
        message =
            "The configured size preset '"
            + key
            + "' is not one of: "
            + string.Join(", ", SizePresets.All.Select(static p => p.Key))
            + ".";
        return false;
    }

    /// <summary>
    /// Resolves the runtime custom preset from the stored width.
    /// </summary>
    /// <param name="settings">The workbook's effective settings.</param>
    /// <param name="preset">The custom preset on success; otherwise null.</param>
    /// <param name="refusal">The typed refusal on failure; otherwise null.</param>
    /// <param name="message">The actionable failure text; otherwise null.</param>
    /// <returns><see langword="true"/> when a valid custom preset was built.</returns>
    /// <remarks>
    /// <b>Width only (R8.9).</b> The custom height was withdrawn because the live height is
    /// the measured rows; <c>SizeHeightCm</c> is a mirror the ribbon maintains, never an
    /// input here. Reading it would let a reserved row refuse a perfectly good width, which
    /// is the defect this method must not reintroduce.
    /// </remarks>
    private static bool TryResolveCustomPreset(
        IReadOnlyDictionary<string, string> settings,
        out SizePreset? preset,
        out SceneBuildRequestRefusal? refusal,
        out string? message)
    {
        preset = null;
        refusal = null;
        message = null;

        if (!TryReadCm(settings, _sizeWidthCmKey, out double widthCm))
        {
            refusal = SceneBuildRequestRefusal.InvalidCustomSize;
            message =
                "The custom width needs 'SizeWidthCm' as centimetres between "
                + CustomSizeCm.MinimumCm.ToString(CultureInfo.InvariantCulture)
                + " and "
                + CustomSizeCm.MaximumCm.ToString(CultureInfo.InvariantCulture)
                + ".";
            return false;
        }

        // A stored value that is merely out of band is clamped, not refused: refusing would
        // collapse the mode and leave the ribbon disagreeing with the workbook.
        preset = SizePresets.Custom(CustomSizeCm.FromClampedWidth(widthCm));
        return true;
    }

    /// <summary>Reads one finite centimetre value, or fails.</summary>
    private static bool TryReadCm(
        IReadOnlyDictionary<string, string> settings,
        string key,
        out double value)
    {
        if (!settings.TryGetValue(key, out string? raw)
            || !double.TryParse(raw, NumberStyles.Float, CultureInfo.InvariantCulture, out value)
            || !double.IsFinite(value))
        {
            value = 0;
            return false;
        }

        return true;
    }

    private static bool TryParseScale(
        IReadOnlyDictionary<string, string> settings,
        out GanttTimeScale scale,
        out GanttPeriodLabelFormat periodFormat)
    {
        scale = GanttTimeScale.Month;
        periodFormat = GanttPeriodLabelFormat.MMM;

        string? scaleText = ReadString(settings, "TimeScale");

        // IDE0046 would fold these two into one condition, and it is right that it
        // can: `A is not null && !B` is `A is null || B`. It is left unfolded because
        // the short-circuit is the point — each parse is skipped when the setting is
        // absent, and folding them hides which one is being talked about.
#pragma warning disable IDE0046
        if (scaleText is not null && !GanttChartSettings.TryParseTimeScale(scaleText, out scale))
        {
            return false;
        }

        string? formatText = ReadString(settings, "PeriodLabelFormat");
        if (formatText is not null && !GanttChartSettings.TryParsePeriodLabelFormat(formatText, out periodFormat))
        {
            return false;
        }
#pragma warning restore IDE0046

        return GanttChartSettings.IsCompatible(scale, periodFormat);
    }

    private static bool TryParseDateFormat(
        IReadOnlyDictionary<string, string> settings,
        out GanttDateDisplayFormat dateFormat)
    {
        dateFormat = GanttDateDisplayFormat.DdMMyyyy;
        // The catalogue key is "DateDisplayFormat" (ADR-0016). This previously read
        // "DateFormat", which is not a key the settings table can ever contain, so the
        // lookup always missed and every chart fell back to DdMMyyyy — the approved
        // setting was unreachable in production while its test injected the key
        // directly and passed.
        string? text = ReadString(settings, _dateFormatKey);

        // Same reason as TryParseScale: the short-circuit is the point.
#pragma warning disable IDE0046
        return text is null || GanttChartSettings.TryParseDateDisplayFormat(text, out dateFormat);
#pragma warning restore IDE0046
    }

    /// <summary>
    /// Explains a plot-geometry refusal in the user's terms, naming the shortfall
    /// where the resolver measured one.
    /// </summary>
    private static string DescribeGeometryRefusal(PlotGeometryOutcome outcome) =>
        outcome.Refusal == PlotGeometryRefusal.InsufficientPlotWidth
            ? "The data panel is "
                + Math.Round(outcome.Geometry!.TextPanelWidthPt)
                + "pt wide, which leaves no room for a readable plot on the chosen "
                + "paper size — it is "
                + Math.Round(outcome.Geometry.ShortfallPt)
                + "pt too wide. Narrow the label columns or choose a larger preset."
            : "The plot area could not be resolved: " + outcome.Refusal + ".";

    private static string? ReadString(IReadOnlyDictionary<string, string> settings, string key) =>
        settings.TryGetValue(key, out string? value) && !string.IsNullOrWhiteSpace(value) ? value : null;

    private static double ReadDouble(
        IReadOnlyDictionary<string, string> settings,
        string key,
        double minimum,
        double fallback) =>
        settings.TryGetValue(key, out string? raw)
        && double.TryParse(raw, NumberStyles.Float, CultureInfo.InvariantCulture, out double parsed)
        && double.IsFinite(parsed)
        && parsed >= minimum
            ? parsed
            : fallback;

    private static bool ReadBool(IReadOnlyDictionary<string, string> settings, string key, bool fallback) =>
        settings.TryGetValue(key, out string? raw)
        && bool.TryParse(raw, out bool parsed)
            ? parsed
            : fallback;

    /// <summary>
    /// Reads the plot-margin preset. An absent or unknown value falls back to the
    /// Windows "Normal" default, matching the catalogue default so a workbook that
    /// never set a margin renders identically to a freshly initialised one.
    /// </summary>
    private static GanttPlotMargin ReadMargin(IReadOnlyDictionary<string, string> settings) =>
        GanttPlotMargins.TryParse(ReadString(settings, _marginKey), out GanttPlotMargin margin)
            ? margin
            : GanttPlotMargins.Default;

    /// <summary>
    /// Reads the custom plot margin in centimetres. Used only when the preset is
    /// <see cref="GanttPlotMargin.Custom"/>; an absent or unparsable value falls back
    /// to the catalogue default, and <see cref="GanttPlotMargins.MarginPt"/> clamps an
    /// out-of-range value rather than producing a negative or unbounded margin.
    /// </summary>
    private static double ReadMarginCm(IReadOnlyDictionary<string, string> settings) =>
        ReadDouble(settings, _marginCmKey, GanttPlotMargins.MinimumCustomCm, GanttPlotMargins.DefaultCustomCm);
}
