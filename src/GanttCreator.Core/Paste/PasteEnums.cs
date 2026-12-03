namespace GanttCreator.Core.Paste;

/// <summary>
/// The paste profile used to interpret header aliases, preamble metadata and row kinds.
/// </summary>
public enum PasteProfile
{
    /// <summary>Any tabular two-to-four-column list.</summary>
    Generic = 0,

    /// <summary>A Primavera P6 export with planned/actual dates, WBS rows and a preamble.</summary>
    P6 = 1,
}

/// <summary>
/// The classification of one pasted input line.
/// </summary>
public enum PasteRowKind
{
    /// <summary>A data row that becomes an activity or milestone.</summary>
    Data = 0,

    /// <summary>An all-empty line.</summary>
    Blank = 1,

    /// <summary>A trailing footer line after the last data row.</summary>
    Footer = 2,

    /// <summary>A P6 WBS summary row.</summary>
    Wbs = 3,

    /// <summary>A recognized P6 metadata line before the header.</summary>
    Preamble = 4,

    /// <summary>The header line.</summary>
    Header = 5,

    /// <summary>A line that cannot be read as a data row.</summary>
    Malformed = 6,

    /// <summary>A parseable row that fails semantic validation.</summary>
    Invalid = 7,
}

/// <summary>
/// The role a pasted column plays in the visible table.
/// </summary>
public enum PasteColumnRole
{
    /// <summary>An unrecognized or deliberately ignored column.</summary>
    Ignore = 0,

    /// <summary>The analyst's optional <c>Activity ID</c> cross-reference.</summary>
    ActivityId = 1,

    /// <summary>The row description.</summary>
    Description = 2,

    /// <summary>A generic start date.</summary>
    Start = 3,

    /// <summary>A generic finish date.</summary>
    Finish = 4,

    /// <summary>A planned start date.</summary>
    PlannedStart = 5,

    /// <summary>A planned finish date.</summary>
    PlannedFinish = 6,

    /// <summary>An actual start date.</summary>
    ActualStart = 7,

    /// <summary>An actual finish date.</summary>
    ActualFinish = 8,

    /// <summary>A P6 WBS code column.</summary>
    Wbs = 9,

    /// <summary>A P6 activity-type or milestone hint column.</summary>
    ActivityType = 10,

    /// <summary>An early-start column; presence opens the preview.</summary>
    EarlyStart = 11,

    /// <summary>A late-start column; presence opens the preview.</summary>
    LateStart = 12,

    /// <summary>An early-finish column; presence opens the preview.</summary>
    EarlyFinish = 13,

    /// <summary>A late-finish column; presence opens the preview.</summary>
    LateFinish = 14,
}

/// <summary>
/// Which mapped date set a payload writes when both planned and actual columns exist.
/// </summary>
public enum PasteDateRole
{
    /// <summary>Use the first mapped start/finish pair and open the preview.</summary>
    Auto = 0,

    /// <summary>Write the planned (or generic) start/finish pair.</summary>
    Planned = 1,

    /// <summary>Write the actual start/finish pair.</summary>
    Actual = 2,
}

/// <summary>
/// The date order used to resolve numeric day/month ambiguity.
/// </summary>
public enum PasteDateGrouping
{
    /// <summary>Read numeric dates day first.</summary>
    DayFirst = 0,

    /// <summary>Read numeric dates month first.</summary>
    MonthFirst = 1,
}

/// <summary>How an all-empty pasted line is handled.</summary>
public enum PasteBlankRowHandling
{
    /// <summary>Write one <c>Spacer</c> row.</summary>
    Spacer = 0,

    /// <summary>Write nothing.</summary>
    Ignore = 1,
}

/// <summary>How a trailing footer line is handled.</summary>
public enum PasteFooterRowHandling
{
    /// <summary>Write nothing.</summary>
    Ignore = 0,

    /// <summary>Write one <c>Spacer</c> row.</summary>
    Spacer = 1,
}

/// <summary>How a P6 WBS summary line is handled.</summary>
public enum PasteWbsRowHandling
{
    /// <summary>Write one <c>Spacer</c> row.</summary>
    Spacer = 0,

    /// <summary>Write nothing.</summary>
    Ignore = 1,

    /// <summary>Treat a dated WBS row as an activity.</summary>
    Activity = 2,
}

/// <summary>
/// A typed reason a paste cannot be parsed or written.
/// </summary>
public enum PasteRefusalKind
{
    /// <summary>No refusal.</summary>
    None = 0,

    /// <summary>No tabular two-to-four-column mapping was found.</summary>
    UnsupportedFormat = 1,

    /// <summary>The row cap was exceeded before any write.</summary>
    TooManyRows = 2,

    /// <summary>A description exceeds the quick-path cap.</summary>
    DescriptionTooLong = 3,

    /// <summary>Numeric dates are ambiguous and no grouping was chosen.</summary>
    AmbiguousDates = 4,

    /// <summary>A date cell cannot be parsed.</summary>
    UnparseableDates = 5,

    /// <summary>Both planned and actual date sets are mapped.</summary>
    BothDateSets = 6,

    /// <summary>A preamble line is not a recognized P6 metadata row.</summary>
    UnrecognizedPreamble = 7,

    /// <summary>Signals disagree about the paste profile.</summary>
    ConflictingProfile = 8,

    /// <summary>No data row remains after the row-handling options.</summary>
    NoDataRows = 9,

    /// <summary>A date falls outside Excel's 1900-system serial range.</summary>
    DateOutOfRange = 10,
}

/// <summary>
/// Fixed limits for the paste capability.
/// </summary>
public static class PasteLimits
{
    /// <summary>The maximum number of rows a single paste writes, including Spacers.</summary>
    public const int MaxRows = 2000;

    /// <summary>The maximum description length on the silent quick path.</summary>
    public const int MaxDescriptionLength = 1024;

    /// <summary>How many non-empty leading lines are scanned for a header.</summary>
    public const int MaxHeaderScanRows = 20;
}
