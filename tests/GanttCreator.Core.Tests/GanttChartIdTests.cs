namespace GanttCreator.Core.Tests;

/// <summary>
/// ADR-0078 D2: a chart's identity is optional, sheet-scoped, and machine-written.
/// </summary>
/// <remarks>
/// Every case is derived from the type's own constants, so a change to the prefix or
/// the length fails these tests instead of leaving them green against a form the
/// product no longer writes.
/// </remarks>
public class GanttChartIdTests
{
    [Fact]
    public void The_default_sentinel_identifies_the_default_chart()
    {
        Assert.True(GanttChartId.Default.IsDefault);
        Assert.Equal(GanttChartId.DefaultValue, GanttChartId.Default.Value);
    }

    [Fact]
    public void A_generated_identifier_has_the_contract_form()
    {
        GanttChartId id = GanttChartId.New();

        Assert.False(id.IsDefault);
        Assert.Equal(GanttChartId.TextLength, id.Value.Length);
        Assert.StartsWith(GanttChartId.Prefix, id.Value, StringComparison.Ordinal);
        Assert.All(
            id.Value[GanttChartId.Prefix.Length..],
            character => Assert.True(character is (>= '0' and <= '9') or (>= 'a' and <= 'f')));
    }

    [Fact]
    public void Two_generated_identifiers_differ() =>
        Assert.NotEqual(GanttChartId.New(), GanttChartId.New());

    [Fact]
    public void A_generated_identifier_round_trips()
    {
        GanttChartId original = GanttChartId.New();

        GanttChartId parsed = GanttChartId.Parse(original.Value);

        Assert.Equal(original, parsed);
        Assert.Equal(original.GetHashCode(), parsed.GetHashCode());
    }

    [Fact]
    public void The_default_text_parses_to_the_sentinel()
    {
        Assert.True(GanttChartId.TryParse(GanttChartId.DefaultValue, out GanttChartId? id));
        Assert.Equal(GanttChartId.Default, id);
    }

    [Fact]
    public void Surrounding_whitespace_is_trimmed_before_parsing()
    {
        GanttChartId original = GanttChartId.New();

        Assert.True(GanttChartId.TryParse("  " + original.Value + "  ", out GanttChartId? id));
        Assert.Equal(original, id);
    }

    [Theory]
    [InlineData(null)]
    [InlineData("")]
    [InlineData("   ")]
    [InlineData("default-ish")]
    [InlineData("1b4e28ba-2fa1-11d2-883f-0016d3cca427")]
    [InlineData("C-0123456789ABCDEF0123456789ABCDEF")]
    [InlineData("c-0123456789abcdef0123456789abcdef")]
    [InlineData("C-0123456789abcdef0123456789abcde")]
    [InlineData("C-0123456789abcdef0123456789abcdef0")]
    [InlineData("C-0123456789abcdef0123456789abcdeg")]
    [InlineData("X-0123456789abcdef0123456789abcdef")]
    public void A_malformed_identifier_is_refused(string? text)
    {
        Assert.False(GanttChartId.TryParse(text, out GanttChartId? id));
        Assert.Null(id);
    }

    [Fact]
    public void Parsing_null_throws_argument_null() =>
        _ = Assert.Throws<ArgumentNullException>(() => GanttChartId.Parse(null));

    [Fact]
    public void Parsing_a_malformed_identifier_throws_format() =>
        _ = Assert.Throws<FormatException>(() => GanttChartId.Parse("not-a-chart"));

    [Fact]
    public void The_text_is_the_string_form()
    {
        GanttChartId id = GanttChartId.New();

        Assert.Equal(id.Value, id.ToString());
    }

    [Fact]
    public void An_identifier_has_one_spelling()
    {
        const string lower = "C-0123456789abcdef0123456789abcdef";

        Assert.Equal(GanttChartId.Parse(lower), GanttChartId.Parse(lower));

        // The upper-case form is refused rather than normalised: a second spelling
        // would let two identities differ only by case.
        Assert.False(GanttChartId.TryParse("C-0123456789ABCDEF0123456789ABCDEF", out GanttChartId? id));
        Assert.Null(id);
    }
}
