using System.Globalization;

namespace GanttCreator.Core.Paste;

/// <summary>
/// The outcome category of one pasted date cell.
/// </summary>
public enum PasteDateStatus
{
    /// <summary>The cell parsed.</summary>
    Ok = 0,

    /// <summary>The cell was empty.</summary>
    Empty = 1,

    /// <summary>The cell cannot be parsed under any accepted family.</summary>
    Malformed = 2,

    /// <summary>The value is outside Excel's 1900-system serial range.</summary>
    OutOfRange = 3,
}

/// <summary>
/// One parsed date cell, carrying the P6 marker fact and any preview requirement.
/// </summary>
/// <param name="Status">The outcome category.</param>
/// <param name="Date">The parsed date when <paramref name="Status"/> is <see cref="PasteDateStatus.Ok"/>.</param>
/// <param name="IsActual">Whether a P6 terminal <c>A</c> marker was stripped from a date that then parsed.</param>
/// <param name="HadTime">Whether a trailing time was dropped.</param>
/// <param name="IsSerial">Whether the value was read as an Excel serial number.</param>
/// <param name="RequiresPreview">Whether the value is ambiguous or month-first and needs the preview.</param>
public sealed record PasteDateParseResult(
    PasteDateStatus Status,
    DateOnly? Date,
    bool IsActual,
    bool HadTime,
    bool IsSerial,
    bool RequiresPreview)
{
    /// <summary>Whether the cell produced a date.</summary>
    public bool Succeeded => Status == PasteDateStatus.Ok;
}

/// <summary>
/// Parses one pasted date cell with a pinned two-digit-year pivot and the documented
/// format families. Culture-invariant; never reads the host culture or current time.
/// </summary>
public static class PasteDateParser
{
    private static readonly string[] _isoFormats =
    [
        "yyyy-MM-dd",
        "yyyy/MM/dd",
        "yyyyMMdd",
    ];

    private static readonly string[] _monthNameFormats =
    [
        "d-MMM-yyyy",
        "dd-MMM-yyyy",
        "d-MMM-yy",
        "dd-MMM-yy",
        "d MMM yyyy",
        "dd MMM yyyy",
        "d MMM yy",
        "dd MMM yy",
    ];

    private static readonly string[] _dayFirstFormats =
    [
        "d/M/yyyy",
        "dd/MM/yyyy",
        "d-M-yyyy",
        "dd-MM-yyyy",
        "d.M.yyyy",
        "dd.MM.yyyy",
        "d/M/yy",
        "dd/MM/yy",
        "d-M-yy",
        "dd-MM-yy",
        "d.M.yy",
        "dd.MM.yy",
    ];

    private static readonly string[] _monthFirstFormats =
    [
        "M/d/yyyy",
        "MM/dd/yyyy",
        "M-d-yyyy",
        "MM-dd-yyyy",
        "M.d.yyyy",
        "MM.dd.yyyy",
        "M/d/yy",
        "MM/dd/yy",
        "M-d-yy",
        "MM-dd-yy",
        "M.d.yy",
        "MM.dd.yy",
    ];

    private static readonly CultureInfo _pivotCulture = CreatePivotCulture();

    /// <summary>
    /// Parses one cell.
    /// </summary>
    /// <param name="raw">The raw pasted text.</param>
    /// <param name="grouping">The numeric grouping to use.</param>
    /// <param name="groupingIsExplicit">Whether the analyst explicitly chose the grouping.</param>
    /// <returns>The parse result.</returns>
    public static PasteDateParseResult Parse(
        string? raw,
        PasteDateGrouping grouping,
        bool groupingIsExplicit)
    {
        if (string.IsNullOrWhiteSpace(raw))
        {
            return new PasteDateParseResult(PasteDateStatus.Empty, null, false, false, false, false);
        }

        string text = raw.Replace('\u00A0', ' ').Trim();
        bool isActual = false;
        if (TryStripMarker(text, out string withoutMarker))
        {
            isActual = true;
            text = withoutMarker;
        }

        if (text.Length == 0)
        {
            return new PasteDateParseResult(PasteDateStatus.Malformed, null, false, false, false, false);
        }

        if (TryUnambiguous(text, out DateOnly unambiguous))
        {
            return new PasteDateParseResult(
                PasteDateStatus.Ok, unambiguous, isActual, false, false, false);
        }

        bool hadTime = false;
        if (TryStripTime(text, out string dateText))
        {
            text = dateText;
            hadTime = true;
            if (TryUnambiguous(text, out DateOnly timeStripped))
            {
                return new PasteDateParseResult(
                    PasteDateStatus.Ok, timeStripped, isActual, true, false, false);
            }
        }

        bool dayFirst = TryExact(text, _dayFirstFormats, out DateOnly dayDate);
        bool monthFirst = TryExact(text, _monthFirstFormats, out DateOnly monthDate);

        if (dayFirst && monthFirst)
        {
            if (dayDate == monthDate)
            {
                return new PasteDateParseResult(
                    PasteDateStatus.Ok, dayDate, isActual, hadTime, false, false);
            }

            DateOnly chosen = grouping == PasteDateGrouping.MonthFirst ? monthDate : dayDate;
            return new PasteDateParseResult(
                PasteDateStatus.Ok, chosen, isActual, hadTime, false, !groupingIsExplicit);
        }

        if (dayFirst)
        {
            return new PasteDateParseResult(
                PasteDateStatus.Ok, dayDate, isActual, hadTime, false, false);
        }

        if (monthFirst)
        {
            DateOnly chosen = monthDate;
            bool requiresPreview = grouping != PasteDateGrouping.MonthFirst;
            return new PasteDateParseResult(
                PasteDateStatus.Ok, chosen, isActual, hadTime, false, requiresPreview);
        }

        return TryParseSerial(text, out DateOnly serialDate, out bool outOfRange)
            ? outOfRange
                ? new PasteDateParseResult(
                    PasteDateStatus.OutOfRange, null, false, hadTime, true, true)
                : new PasteDateParseResult(
                    PasteDateStatus.Ok, serialDate, isActual, hadTime, true, true)
            : new PasteDateParseResult(
                PasteDateStatus.Malformed, null, false, hadTime, false, false);
    }

    private static bool TryUnambiguous(string text, out DateOnly date) =>
        TryExact(text, _isoFormats, out date) || TryExact(text, _monthNameFormats, out date);

    private static bool TryExact(string text, string[] formats, out DateOnly date)
    {
        date = default;
        if (!DateTime.TryParseExact(
                text,
                formats,
                _pivotCulture,
                DateTimeStyles.None,
                out DateTime parsed))
        {
            return false;
        }

        date = DateOnly.FromDateTime(parsed);
        return true;
    }

    private static bool TryParseSerial(string text, out DateOnly date, out bool outOfRange)
    {
        date = default;
        outOfRange = false;

        if (!double.TryParse(
                text,
                NumberStyles.Float,
                CultureInfo.InvariantCulture,
                out double serial))
        {
            return false;
        }

        if (serial is < ExcelCellConverter.MinSerial or > ExcelCellConverter.MaxSerial)
        {
            outOfRange = true;
            return true;
        }

        if (!ExcelDateSystemConverter.Instance.TryConvertDate(
                serial,
                ExcelDateSystemKind.Windows1900,
                out DateOnly? converted)
            || converted is null)
        {
            return false;
        }

        date = converted.Value;
        return true;
    }

    private static bool TryStripMarker(string text, out string stripped)
    {
        stripped = text;
        if (text.Length < 2)
        {
            return false;
        }

        char last = text[^1];
        if (last is not ('A' or 'a'))
        {
            return false;
        }

        char preceding = text[^2];
        if (!char.IsDigit(preceding) && !char.IsLetter(preceding) && !char.IsWhiteSpace(preceding))
        {
            return false;
        }

        stripped = text[..^1].TrimEnd();
        return stripped.Length > 0;
    }

    private static bool TryStripTime(string text, out string dateText)
    {
        dateText = string.Empty;
        int cut = -1;

        int t = text.IndexOf('T', StringComparison.Ordinal);
        if (t > 0 && t < text.Length - 1 && char.IsDigit(text[t + 1]))
        {
            cut = t;
        }
        else
        {
            int space = text.IndexOf(' ', StringComparison.Ordinal);
            if (space > 0)
            {
                cut = space;
            }
        }

        if (cut <= 0)
        {
            return false;
        }

        string remainder = text[(cut + 1)..].TrimStart();
        if (!remainder.Contains(':', StringComparison.Ordinal) || !remainder.Any(char.IsDigit))
        {
            return false;
        }

        string candidate = text[..cut].TrimEnd();
        if (candidate.Length == 0)
        {
            return false;
        }

        dateText = candidate;
        return true;
    }

    private static CultureInfo CreatePivotCulture()
    {
        CultureInfo culture = (CultureInfo)CultureInfo.InvariantCulture.Clone();
        culture.DateTimeFormat.Calendar =
            new GregorianCalendar(GregorianCalendarTypes.Localized) { TwoDigitYearMax = 2029 };
        return culture;
    }
}
