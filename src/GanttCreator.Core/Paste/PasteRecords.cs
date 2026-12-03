namespace GanttCreator.Core.Paste;

/// <summary>
/// The options the silent path and the preview apply when parsing a paste.
/// </summary>
public sealed record PasteParseOptions
{
    /// <summary>The default silent-path options.</summary>
    public static PasteParseOptions QuickDefault { get; } = new();

    /// <summary>An explicit profile override, or <see langword="null"/> for auto-detection.</summary>
    public PasteProfile? ProfileOverride { get; init; }

    /// <summary>Whether a header-mapped <c>Activity ID</c> column is written.</summary>
    public bool IncludeActivityId { get; init; } = true;

    /// <summary>How blank lines are handled.</summary>
    public PasteBlankRowHandling BlankRows { get; init; } = PasteBlankRowHandling.Spacer;

    /// <summary>How footer lines are handled.</summary>
    public PasteFooterRowHandling FooterRows { get; init; } = PasteFooterRowHandling.Ignore;

    /// <summary>How P6 WBS lines are handled.</summary>
    public PasteWbsRowHandling WbsRows { get; init; } = PasteWbsRowHandling.Spacer;

    /// <summary>
    /// Which mapped date set to write when both planned and actual columns exist.
    /// </summary>
    public PasteDateRole DateRole { get; init; } = PasteDateRole.Auto;

    /// <summary>
    /// Per-row type choices from the preview, keyed by the one-based input line.
    /// A choice replaces the classified type for that data row.
    /// </summary>
    public IReadOnlyDictionary<int, GanttEntityType> TypeOverrides { get; init; } =
        new Dictionary<int, GanttEntityType>();

    /// <summary>The numeric date grouping used when the analyst has chosen one.</summary>
    public PasteDateGrouping DateGrouping { get; init; } = PasteDateGrouping.DayFirst;

    /// <summary>
    /// Whether <see cref="DateGrouping"/> was explicitly chosen. When false, an ambiguous
    /// numeric date blocks the silent path and opens the preview.
    /// </summary>
    public bool DateGroupingIsExplicit { get; init; }
}

/// <summary>
/// One parsed input line, with its row kind, classified type and validation state.
/// </summary>
public sealed record PasteDraftRow
{
    /// <summary>The one-based physical input line.</summary>
    public required int InputLineNumber { get; init; }

    /// <summary>The classified row kind.</summary>
    public required PasteRowKind Kind { get; init; }

    /// <summary>The pasted <c>Activity ID</c>, or <see langword="null"/> when absent.</summary>
    public string? ActivityId { get; init; }

    /// <summary>The normalized description.</summary>
    public string Description { get; init; } = string.Empty;

    /// <summary>The parsed start date.</summary>
    public DateOnly? Start { get; init; }

    /// <summary>The parsed finish date.</summary>
    public DateOnly? Finish { get; init; }

    /// <summary>The classified catalogue type.</summary>
    public GanttEntityType Type { get; init; }

    /// <summary>The catalogue display name written to <c>Type</c>.</summary>
    public string TypeDisplayName { get; init; } = string.Empty;

    /// <summary>Non-blocking findings for this line.</summary>
    public IReadOnlyList<string> Warnings { get; init; } = [];

    /// <summary>The first blocking reason, or <see langword="null"/> when the row is valid.</summary>
    public string? Reason { get; init; }

    /// <summary>Whether the row passes draft-only validation.</summary>
    public bool IsValid { get; init; }

    /// <summary>Whether the row is written after the selected row-handling options.</summary>
    public bool IsIncluded { get; init; }

    /// <summary>The neutral row built for the write, when the row is included and valid.</summary>
    public GanttRowDto? Dto { get; init; }
}

/// <summary>
/// Counts produced by one parse.
/// </summary>
public sealed record PasteParseSummary(
    int TotalLines,
    int PreambleLines,
    int HeaderLines,
    int DataRows,
    int BlankRows,
    int FooterRows,
    int WbsRows,
    int MalformedRows,
    int InvalidRows,
    int RowsToWrite);

/// <summary>
/// The full result of parsing a pasted list.
/// </summary>
public sealed record PasteParseResult
{
    /// <summary>The detected or overridden profile.</summary>
    public required PasteProfile Profile { get; init; }

    /// <summary>The inferred delimiter, or <see langword="null"/> when the text had no table.</summary>
    public PasteDelimiter? Delimiter { get; init; }

    /// <summary>Every parsed line, in input order.</summary>
    public required IReadOnlyList<PasteDraftRow> Rows { get; init; }

    /// <summary>The parse counts.</summary>
    public required PasteParseSummary Summary { get; init; }

    /// <summary>The typed refusal, or <see langword="null"/> when parsing produced writable rows.</summary>
    public PasteRefusalKind? Refusal { get; init; }

    /// <summary>A user-safe refusal sentence.</summary>
    public string? RefusalMessage { get; init; }

    /// <summary>Whether every silent-path confidence rule passed.</summary>
    public required bool IsHighConfidence { get; init; }

    /// <summary>Why the preview is required; empty on the high-confidence path.</summary>
    public required IReadOnlyList<string> PreviewReasons { get; init; }

    /// <summary>The valid, included rows in paste order.</summary>
    public IReadOnlyList<PasteDraftRow> IncludedRows =>
        [.. Rows.Where(row => row.IsIncluded && row.IsValid)];
}

/// <summary>
/// The delimiter inferred for a pasted table.
/// </summary>
public enum PasteDelimiter
{
    /// <summary>Tab-separated fields.</summary>
    Tab = 0,

    /// <summary>Comma-separated fields.</summary>
    Comma = 1,

    /// <summary>Semicolon-separated fields.</summary>
    Semicolon = 2,
}
