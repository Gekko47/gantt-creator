using GanttCreator.Core.Paste;

namespace GanttCreator.Core.Tests;

public sealed class PasteDateParserFlagTests
{
    [Theory]
    [InlineData(null)]
    [InlineData("")]
    [InlineData("   ")]
    public void Parse_reports_an_empty_cell_with_no_flags(string? raw)
    {
        PasteDateParseResult result = PasteDateParser.Parse(raw, PasteDateGrouping.DayFirst, groupingIsExplicit: false);

        Assert.Equal(PasteDateStatus.Empty, result.Status);
        Assert.Null(result.Date);
        Assert.False(result.IsActual);
        Assert.False(result.HadTime);
        Assert.False(result.IsSerial);
        Assert.False(result.RequiresPreview);
    }

    [Fact]
    public void Parse_reports_a_stripped_time()
    {
        PasteDateParseResult result = PasteDateParser.Parse(
            "2024-01-01T10:00", PasteDateGrouping.DayFirst, groupingIsExplicit: false);

        Assert.Equal(PasteDateStatus.Ok, result.Status);
        Assert.Equal(new DateOnly(2024, 1, 1), result.Date);
        Assert.True(result.HadTime);
        Assert.False(result.IsSerial);
        Assert.False(result.RequiresPreview);
    }

    [Fact]
    public void Parse_reports_an_ambiguous_numeric_date_as_requiring_preview()
    {
        PasteDateParseResult result = PasteDateParser.Parse(
            "12/03/2024", PasteDateGrouping.DayFirst, groupingIsExplicit: false);

        Assert.Equal(new DateOnly(2024, 3, 12), result.Date);
        Assert.True(result.RequiresPreview);
    }

    [Fact]
    public void Parse_does_not_require_preview_when_the_grouping_was_chosen()
    {
        PasteDateParseResult result = PasteDateParser.Parse(
            "12/03/2024", PasteDateGrouping.DayFirst, groupingIsExplicit: true);

        Assert.Equal(new DateOnly(2024, 3, 12), result.Date);
        Assert.False(result.RequiresPreview);
    }

    [Fact]
    public void Parse_reads_the_month_first_grouping_on_request()
    {
        PasteDateParseResult result = PasteDateParser.Parse(
            "12/03/2024", PasteDateGrouping.MonthFirst, groupingIsExplicit: true);

        Assert.Equal(new DateOnly(2024, 12, 3), result.Date);
        Assert.False(result.RequiresPreview);
    }

    [Fact]
    public void Parse_reads_a_day_first_only_date_without_a_preview()
    {
        PasteDateParseResult result = PasteDateParser.Parse(
            "13/03/2024", PasteDateGrouping.DayFirst, groupingIsExplicit: false);

        Assert.Equal(new DateOnly(2024, 3, 13), result.Date);
        Assert.False(result.RequiresPreview);
    }

    [Fact]
    public void Parse_requires_a_preview_for_a_month_first_only_date()
    {
        PasteDateParseResult result = PasteDateParser.Parse(
            "03/13/2024", PasteDateGrouping.DayFirst, groupingIsExplicit: false);

        Assert.Equal(new DateOnly(2024, 3, 13), result.Date);
        Assert.True(result.RequiresPreview);
    }

    [Fact]
    public void Parse_reads_a_month_first_only_date_quietly_under_the_month_first_grouping()
    {
        PasteDateParseResult result = PasteDateParser.Parse(
            "03/13/2024", PasteDateGrouping.MonthFirst, groupingIsExplicit: false);

        Assert.Equal(new DateOnly(2024, 3, 13), result.Date);
        Assert.False(result.RequiresPreview);
    }

    [Fact]
    public void Parse_reports_a_serial_and_its_actual_marker()
    {
        PasteDateParseResult result = PasteDateParser.Parse(
            "44000 A", PasteDateGrouping.DayFirst, groupingIsExplicit: false);

        Assert.Equal(PasteDateStatus.Ok, result.Status);
        Assert.True(result.IsSerial);
        Assert.True(result.IsActual);
        Assert.False(result.HadTime);
    }

    [Fact]
    public void Parse_reports_out_of_range_and_requires_a_preview()
    {
        PasteDateParseResult result = PasteDateParser.Parse(
            "2958466", PasteDateGrouping.DayFirst, groupingIsExplicit: false);

        Assert.Equal(PasteDateStatus.OutOfRange, result.Status);
        Assert.Null(result.Date);
        Assert.True(result.IsSerial);
        Assert.True(result.RequiresPreview);
        Assert.False(result.IsActual);
    }

    [Fact]
    public void Parse_reports_malformed_without_flags()
    {
        PasteDateParseResult result = PasteDateParser.Parse(
            "nonsense", PasteDateGrouping.DayFirst, groupingIsExplicit: false);

        Assert.Equal(PasteDateStatus.Malformed, result.Status);
        Assert.Null(result.Date);
        Assert.False(result.IsActual);
        Assert.False(result.HadTime);
        Assert.False(result.IsSerial);
        Assert.False(result.RequiresPreview);
    }

    [Theory]
    [InlineData("A")]
    [InlineData("2024-01-01-A")]
    public void Parse_does_not_read_a_marker_without_a_date_before_it(string raw)
    {
        PasteDateParseResult result = PasteDateParser.Parse(
            raw, PasteDateGrouping.DayFirst, groupingIsExplicit: false);

        Assert.Equal(PasteDateStatus.Malformed, result.Status);
        Assert.False(result.IsActual);
    }

    [Fact]
    public void Parse_reads_a_trailing_actual_marker_after_trimming()
    {
        PasteDateParseResult result = PasteDateParser.Parse(
            " 2024-01-01 A ", PasteDateGrouping.DayFirst, groupingIsExplicit: false);

        Assert.Equal(PasteDateStatus.Ok, result.Status);
        Assert.Equal(new DateOnly(2024, 1, 1), result.Date);
        Assert.True(result.IsActual);
    }

    [Theory]
    [InlineData("05/01/24")]
    [InlineData("05.01.24")]
    [InlineData("5-1-24")]
    public void Parse_reads_a_dotted_or_dashed_two_digit_year_as_day_first(string raw)
    {
        PasteDateParseResult result = PasteDateParser.Parse(
            raw, PasteDateGrouping.DayFirst, groupingIsExplicit: true);

        Assert.Equal(PasteDateStatus.Ok, result.Status);
        Assert.Equal(new DateOnly(2024, 1, 5), result.Date);
    }

    [Theory]
    [InlineData("01.05.24")]
    [InlineData("01-05-24")]
    [InlineData("1.5.24")]
    public void Parse_reads_a_dotted_or_dashed_two_digit_year_as_month_first(string raw)
    {
        PasteDateParseResult result = PasteDateParser.Parse(
            raw, PasteDateGrouping.MonthFirst, groupingIsExplicit: true);

        Assert.Equal(PasteDateStatus.Ok, result.Status);
        Assert.Equal(new DateOnly(2024, 1, 5), result.Date);
    }
}
