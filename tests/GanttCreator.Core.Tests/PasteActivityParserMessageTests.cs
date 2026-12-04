using GanttCreator.Core.Paste;

namespace GanttCreator.Core.Tests;

/// <summary>
/// Every refusal message and preview reason the parser can produce, asserted verbatim: they are
/// the string the preview shows the user, so a changed or emptied message is a changed contract.
/// Also pins the row-limit boundary and the structural-row reason shape.
/// </summary>
public sealed class PasteActivityParserMessageTests
{
    [Fact]
    public void A_single_column_is_refused_with_its_message()
    {
        PasteParseResult result = ActivityPasteParser.Parse("Design");

        Assert.Equal(PasteRefusalKind.UnsupportedFormat, result.Refusal);
        Assert.Equal("A single column cannot supply a date.", result.RefusalMessage);
    }

    [Fact]
    public void A_duplicate_description_header_is_refused_with_its_message()
    {
        PasteParseResult result = ActivityPasteParser.Parse(
            "Description\tDescription\tStart\nDesign\tBuild\t2024-01-01");

        Assert.Equal("The description header resolves more than once.", result.RefusalMessage);
    }

    [Fact]
    public void A_duplicate_activity_id_header_is_refused_with_its_message()
    {
        PasteParseResult result = ActivityPasteParser.Parse(
            "Activity ID\tActivity ID\tDescription\tStart\nA-1\tA-2\tDesign\t2024-01-01");

        Assert.Equal("The Activity ID header resolves more than once.", result.RefusalMessage);
    }

    [Fact]
    public void A_header_without_a_description_has_no_refusal_message()
    {
        // The description is optional when dates are mapped (owner ruling 2026-12-04), so this
        // payload must reach the writer instead of producing a message.
        PasteParseResult result = ActivityPasteParser.Parse("Start\tFinish\n2024-01-01\t2024-01-05");

        Assert.Null(result.Refusal);
        Assert.Null(result.RefusalMessage);
    }

    [Fact]
    public void A_header_without_a_date_is_refused_with_its_message()
    {
        PasteParseResult result = ActivityPasteParser.Parse("Description\tActivity ID\nDesign\tA-1");

        Assert.Equal("The header has no start or finish column.", result.RefusalMessage);
    }

    [Fact]
    public void More_rows_than_the_limit_are_refused_with_their_message()
    {
        string row = "Design\t2024-01-01";
        string text = string.Join('\n', Enumerable.Repeat(row, PasteLimits.MaxRows + 1));

        PasteParseResult result = ActivityPasteParser.Parse(text);

        Assert.Equal(PasteRefusalKind.TooManyRows, result.Refusal);
        Assert.Equal($"The paste has more than {PasteLimits.MaxRows} rows.", result.RefusalMessage);
    }

    [Fact]
    public void Exactly_the_limit_is_not_refused_for_its_size()
    {
        string row = "Design\t2024-01-01";
        string text = string.Join('\n', Enumerable.Repeat(row, PasteLimits.MaxRows));

        PasteParseResult result = ActivityPasteParser.Parse(text);

        Assert.NotEqual(PasteRefusalKind.TooManyRows, result.Refusal);
    }

    [Fact]
    public void No_writable_row_is_refused_with_its_message()
    {
        PasteParseResult result = ActivityPasteParser.Parse(
            "Description\tStart\tFinish\nDesign\t2024-01-05\t2024-01-01");

        Assert.Equal(PasteRefusalKind.NoDataRows, result.Refusal);
        Assert.Equal("No row can be written.", result.RefusalMessage);
    }

    [Fact]
    public void An_inverted_span_carries_its_row_reason()
    {
        PasteParseResult result = ActivityPasteParser.Parse(
            "Description\tStart\tFinish\nDesign\t2024-01-05\t2024-01-01");

        Assert.Contains(result.Rows, static row => row.Reason == "Start is after Finish.");
    }

    [Fact]
    public void An_unreadable_date_carries_its_row_reason()
    {
        PasteParseResult result = ActivityPasteParser.Parse("Description\tStart\nDesign\tnot-a-date");

        Assert.Contains(result.Rows, static row => row.Reason == "A date cannot be parsed.");
    }

    [Fact]
    public void An_unrecognised_header_label_adds_its_preview_reason()
    {
        PasteParseResult result = ActivityPasteParser.Parse(
            "Description\tStart\tFinish\tActivity ID\tNotes\n"
            + "Design\t2024-01-01\t2024-01-05\tA-1\tnone");

        Assert.Contains(
            result.PreviewReasons,
            static reason => reason == "A column label is not recognised and is skipped.");
    }

    [Fact]
    public void A_four_column_header_without_an_id_adds_its_preview_reason()
    {
        PasteParseResult result = ActivityPasteParser.Parse(
            "Description\tStart\tFinish\tWBS\nDesign\t2024-01-01\t2024-01-05\t1.2");

        Assert.Contains(
            result.PreviewReasons,
            static reason => reason == "A four-column payload needs an Activity ID header.");
    }

    [Fact]
    public void A_bare_id_header_adds_its_preview_reason()
    {
        PasteParseResult result = ActivityPasteParser.Parse(
            "Id\tDescription\tStart\nA-1\tDesign\t2024-01-01");

        Assert.Contains(
            result.PreviewReasons,
            static reason => reason == "A bare Id header is mapped only in the preview.");
    }

    [Fact]
    public void An_actual_marker_without_p6_headers_adds_no_preview_reason()
    {
        PasteParseResult result = ActivityPasteParser.Parse(
            "Description\tStart\nDesign\t2024-01-01 A");

        Assert.DoesNotContain(
            result.PreviewReasons,
            static reason => reason == "A P6 actual marker appears without P6 headers.");
        Assert.True(result.IsHighConfidence, string.Join("|", result.PreviewReasons));
    }

    [Fact]
    public void An_included_spacer_row_has_no_reason_and_no_warning()
    {
        PasteParseResult result = ActivityPasteParser.Parse(
            "Description\tStart\nDesign\t2024-01-01\n\nBuild\t2024-01-06");

        PasteDraftRow spacer = Assert.Single(
            result.IncludedRows, static row => row.Kind == PasteRowKind.Blank);
        Assert.Null(spacer.Reason);
        Assert.Empty(spacer.Warnings);
    }

    [Fact]
    public void A_validator_rejected_data_row_is_counted_invalid()
    {
        PasteParseOptions options = PasteParseOptions.QuickDefault with
        {
            TypeOverrides = new Dictionary<int, GanttEntityType> { [2] = GanttEntityType.AsPlannedActivity },
        };

        PasteParseResult result = ActivityPasteParser.Parse(
            "Description\tStart\nDesign\t2024-01-01", options);

        Assert.Equal(1, result.Summary.InvalidRows);
        Assert.Empty(result.IncludedRows);
        Assert.Contains(
            result.Rows,
            static row => row.Kind == PasteRowKind.Data && !row.IsValid && row.Reason is not null);
    }
}
