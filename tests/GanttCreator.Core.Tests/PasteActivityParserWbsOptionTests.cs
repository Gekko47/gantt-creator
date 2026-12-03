using GanttCreator.Core.Paste;

namespace GanttCreator.Core.Tests;

public sealed class PasteActivityParserWbsOptionTests
{
    private static string Text(params string[][] rows) =>
        string.Join('\n', rows.Select(row => string.Join('\t', row)));

    private static readonly string[][] _summaryHeader =
    [
        ["Id", "Description", "Activity Type", "Start", "Finish"],
        ["A1", "Design", "Summary", "2024-01-01", "2024-01-05"],
    ];

    [Fact]
    public void Parse_warns_when_a_dated_wbs_row_becomes_a_spacer()
    {
        PasteParseResult result = ActivityPasteParser.Parse(Text(_summaryHeader));

        PasteDraftRow row = result.Rows[1];
        Assert.Equal(PasteRowKind.Wbs, row.Kind);
        Assert.True(row.IsIncluded);
        Assert.Equal(GanttEntityType.Spacer, row.Type);
        Assert.Contains("WBS row written as Spacer; its dates are ignored.", row.Warnings);
    }

    [Fact]
    public void Parse_writes_a_dated_wbs_row_as_an_activity_when_asked()
    {
        PasteParseResult result = ActivityPasteParser.Parse(
            Text(_summaryHeader),
            new PasteParseOptions { WbsRows = PasteWbsRowHandling.Activity });

        PasteDraftRow row = result.Rows[1];
        Assert.Equal(PasteRowKind.Data, row.Kind);
        Assert.Equal(new DateOnly(2024, 1, 1), row.Start);
        Assert.Equal(new DateOnly(2024, 1, 5), row.Finish);
        Assert.DoesNotContain("WBS row written as Spacer; its dates are ignored.", row.Warnings);
    }

    [Fact]
    public void Parse_writes_an_undated_wbs_row_as_a_spacer_activity_row_when_asked()
    {
        PasteParseResult result = ActivityPasteParser.Parse(
            Text(
                ["Id", "Description", "Activity Type", "Start", "Finish"],
                ["A1", "Design", "Summary", "", ""]),
            new PasteParseOptions { WbsRows = PasteWbsRowHandling.Activity });

        PasteDraftRow row = result.Rows[1];
        Assert.Equal(PasteRowKind.Wbs, row.Kind);
        Assert.True(row.IsIncluded);
        Assert.Equal(GanttEntityType.Spacer, row.Type);
        Assert.Equal(1, result.Summary.RowsToWrite);
    }

    [Fact]
    public void Parse_ignores_a_wbs_row_and_validates_no_dto_for_it()
    {
        PasteParseResult result = ActivityPasteParser.Parse(
            Text(_summaryHeader),
            new PasteParseOptions { WbsRows = PasteWbsRowHandling.Ignore });

        PasteDraftRow row = result.Rows[1];
        Assert.Equal(PasteRowKind.Wbs, row.Kind);
        Assert.False(row.IsIncluded);
        Assert.Equal("WBS row ignored.", row.Reason);
        Assert.Null(row.Dto);
        Assert.Equal(0, result.Summary.RowsToWrite);
        Assert.Equal(PasteRefusalKind.NoDataRows, result.Refusal);
    }

    [Fact]
    public void Parse_keeps_a_start_only_row_as_a_written_milestone()
    {
        PasteParseResult result = ActivityPasteParser.Parse(
            Text(
                ["Description", "Start"],
                ["Design", "2024-01-01"]));

        PasteDraftRow row = Assert.Single(result.IncludedRows);
        Assert.Equal(PasteRowKind.Data, row.Kind);
        Assert.Equal(new DateOnly(2024, 1, 1), row.Start);
        Assert.Null(row.Finish);
        Assert.DoesNotContain("Start is after Finish on a row.", result.PreviewReasons);
        Assert.NotNull(row.Dto);
    }

    [Fact]
    public void Parse_rejects_a_row_whose_start_is_after_its_finish()
    {
        PasteParseResult result = ActivityPasteParser.Parse(
            Text(
                ["Description", "Start", "Finish"],
                ["Design", "2024-01-05", "2024-01-01"]));

        PasteDraftRow row = result.Rows[1];
        Assert.Equal(PasteRowKind.Invalid, row.Kind);
        Assert.False(row.IsIncluded);
        Assert.Equal("Start is after Finish.", row.Reason);
        Assert.Contains("Start is after Finish on a row.", result.PreviewReasons);
        Assert.Null(row.Dto);
    }

    [Fact]
    public void Parse_accepts_a_description_of_exactly_the_quick_path_cap()
    {
        string description = new('x', PasteLimits.MaxDescriptionLength);

        PasteParseResult result = ActivityPasteParser.Parse(
            Text(
                ["Description", "Start"],
                [description, "2024-01-01"]));

        PasteDraftRow row = result.Rows[1];
        Assert.Equal(PasteRowKind.Data, row.Kind);
        Assert.DoesNotContain("A description exceeds the quick-path cap.", result.PreviewReasons);
    }
}
