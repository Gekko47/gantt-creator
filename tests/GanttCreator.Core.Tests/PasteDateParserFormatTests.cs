using GanttCreator.Core.Paste;

namespace GanttCreator.Core.Tests;

/// <summary>
/// The format families <see cref="PasteDateParser"/> documents, one positive fixture per
/// family and per day-width: <c>d</c> accepts one or two digits while <c>dd</c> accepts two, so
/// each alias in the arrays is behaviourally distinct and each needs its own payload. Also pins
/// the P6 marker, the time-suffix rules and the serial bounds.
/// </summary>
public sealed class PasteDateParserFormatTests
{
    [Theory]
    [InlineData("2024-01-31")]
    [InlineData("2024/01/31")]
    [InlineData("20240131")]
    public void Iso_formats_parse_without_ambiguity(string text)
    {
        PasteDateParseResult result = Parse(text);

        Assert.Equal(PasteDateStatus.Ok, result.Status);
        Assert.Equal(new DateOnly(2024, 1, 31), result.Date);
        Assert.False(result.IsSerial);
        Assert.False(result.HadTime);
        Assert.False(result.RequiresPreview);
    }

    [Theory]
    [InlineData("1-Jan-2024")]
    [InlineData("31-Jan-2024")]
    [InlineData("1 Jan 2024")]
    [InlineData("31 Jan 2024")]
    [InlineData("1-Jan-24")]
    [InlineData("31-Jan-24")]
    [InlineData("1 Jan 24")]
    [InlineData("31 Jan 24")]
    public void Month_name_formats_parse_both_day_widths(string text)
    {
        PasteDateParseResult result = Parse(text);

        Assert.Equal(PasteDateStatus.Ok, result.Status);
        Assert.NotNull(result.Date);
        Assert.Equal(1, result.Date!.Value.Month);
        Assert.False(result.RequiresPreview);
    }

    [Theory]
    [InlineData("1/1/2024")]
    [InlineData("31/1/2024")]
    [InlineData("1-1-2024")]
    [InlineData("31-1-2024")]
    [InlineData("1.1.2024")]
    [InlineData("31.1.2024")]
    [InlineData("01/01/2024")]
    [InlineData("31/01/2024")]
    [InlineData("1/1/24")]
    [InlineData("31/1/24")]
    [InlineData("1-1-24")]
    [InlineData("31-1-24")]
    [InlineData("1.1.24")]
    [InlineData("31.1.24")]
    [InlineData("01/01/24")]
    [InlineData("31/01/24")]
    public void Day_first_formats_parse_a_day_above_twelve_without_the_preview(string text)
    {
        PasteDateParseResult result = Parse(text);

        Assert.Equal(PasteDateStatus.Ok, result.Status);
        Assert.NotNull(result.Date);
        Assert.Equal(1, result.Date!.Value.Month);
        Assert.False(result.RequiresPreview);
    }

    [Theory]
    [InlineData("1/31/2024")]
    [InlineData("1-31-2024")]
    [InlineData("1.31.2024")]
    [InlineData("01/31/2024")]
    [InlineData("1/31/24")]
    [InlineData("1-31-24")]
    [InlineData("1.31.24")]
    [InlineData("01/31/24")]
    public void Month_first_formats_parse_and_require_the_preview_under_day_first(string text)
    {
        PasteDateParseResult result = Parse(text);

        Assert.Equal(PasteDateStatus.Ok, result.Status);
        Assert.NotNull(result.Date);
        Assert.Equal(1, result.Date!.Value.Month);
        Assert.Equal(31, result.Date!.Value.Day);
        Assert.True(result.RequiresPreview);
    }

    [Fact]
    public void A_numeric_date_that_reads_both_ways_follows_the_explicit_grouping()
    {
        PasteDateParseResult dayFirst = PasteDateParser.Parse(
            "1/2/2024", PasteDateGrouping.DayFirst, groupingIsExplicit: true);
        PasteDateParseResult monthFirst = PasteDateParser.Parse(
            "1/2/2024", PasteDateGrouping.MonthFirst, groupingIsExplicit: true);

        Assert.Equal(new DateOnly(2024, 2, 1), dayFirst.Date);
        Assert.Equal(new DateOnly(2024, 1, 2), monthFirst.Date);
        Assert.False(dayFirst.RequiresPreview);
        Assert.False(monthFirst.RequiresPreview);
    }

    [Fact]
    public void A_numeric_date_that_reads_both_ways_requires_the_preview_when_the_grouping_is_implicit()
    {
        PasteDateParseResult result = PasteDateParser.Parse(
            "1/2/2024", PasteDateGrouping.DayFirst, groupingIsExplicit: false);

        Assert.Equal(new DateOnly(2024, 2, 1), result.Date);
        Assert.True(result.RequiresPreview);
    }

    [Fact]
    public void A_numeric_date_that_reads_the_same_both_ways_is_not_ambiguous()
    {
        PasteDateParseResult result = PasteDateParser.Parse(
            "2/2/2024", PasteDateGrouping.DayFirst, groupingIsExplicit: false);

        Assert.Equal(new DateOnly(2024, 2, 2), result.Date);
        Assert.False(result.RequiresPreview);
    }

    [Theory]
    [InlineData("2024-01-31 14:30")]
    [InlineData("2024-01-31T14:30")]
    public void A_trailing_time_is_dropped_and_reported(string text)
    {
        PasteDateParseResult result = Parse(text);

        Assert.Equal(PasteDateStatus.Ok, result.Status);
        Assert.Equal(new DateOnly(2024, 1, 31), result.Date);
        Assert.True(result.HadTime);
        Assert.False(result.IsSerial);
    }

    [Theory]
    [InlineData("2024-01-31T")]
    [InlineData("2024-01-31 31")]
    public void A_space_or_trailing_t_without_a_time_is_not_stripped(string text)
    {
        PasteDateParseResult result = Parse(text);

        Assert.Equal(PasteDateStatus.Malformed, result.Status);
        Assert.False(result.HadTime);
    }

    [Fact]
    public void A_terminal_actual_marker_is_stripped_and_reported()
    {
        PasteDateParseResult result = Parse("2024-01-31 A");

        Assert.Equal(PasteDateStatus.Ok, result.Status);
        Assert.Equal(new DateOnly(2024, 1, 31), result.Date);
        Assert.True(result.IsActual);
    }

    [Fact]
    public void A_two_character_marker_cell_still_strips_the_marker()
    {
        PasteDateParseResult result = Parse("1A");

        Assert.Equal(PasteDateStatus.Ok, result.Status);
        Assert.True(result.IsActual);
        Assert.True(result.IsSerial);
    }

    [Fact]
    public void A_marker_without_a_date_is_malformed()
    {
        PasteDateParseResult result = Parse("A");

        Assert.Equal(PasteDateStatus.Malformed, result.Status);
        Assert.False(result.IsActual);
    }

    [Fact]
    public void A_serial_at_the_lower_bound_is_read()
    {
        PasteDateParseResult result = Parse("1");

        Assert.Equal(PasteDateStatus.Ok, result.Status);
        Assert.True(result.IsSerial);
        Assert.True(result.RequiresPreview);
    }

    [Fact]
    public void A_serial_at_the_upper_bound_is_read()
    {
        PasteDateParseResult result = Parse("2958465");

        Assert.Equal(PasteDateStatus.Ok, result.Status);
        Assert.True(result.IsSerial);
        Assert.True(result.RequiresPreview);
    }

    [Theory]
    [InlineData("0")]
    [InlineData("-1")]
    [InlineData("2958466")]
    public void A_serial_outside_the_supported_range_is_refused(string text)
    {
        PasteDateParseResult result = Parse(text);

        Assert.Equal(PasteDateStatus.OutOfRange, result.Status);
        Assert.Null(result.Date);
        Assert.True(result.IsSerial);
    }

    [Theory]
    [InlineData(null)]
    [InlineData("")]
    [InlineData("   ")]
    public void An_empty_cell_reports_empty(string? text)
    {
        PasteDateParseResult result = Parse(text);

        Assert.Equal(PasteDateStatus.Empty, result.Status);
        Assert.Null(result.Date);
    }

    private static PasteDateParseResult Parse(string? text) =>
        PasteDateParser.Parse(text, PasteDateGrouping.DayFirst, groupingIsExplicit: true);
}
