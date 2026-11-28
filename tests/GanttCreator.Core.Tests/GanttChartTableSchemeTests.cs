namespace GanttCreator.Core.Tests;

/// <summary>
/// ADR-0078 D1/D3: the data-table naming scheme that lets one workbook carry several
/// chart sheets without a second helper sheet.
/// </summary>
/// <remarks>
/// The scheme is the base name plus <c>_N</c>, and Excel's own copied-table form (the
/// base name plus a bare digit) must stay foreign, because the add-in assigns every
/// chart's table name itself. Every assertion derives from
/// <see cref="GanttTableSchema.TableName"/> or from the contract's own generator.
/// </remarks>
public class GanttChartTableSchemeTests
{
    private static string Base_ => GanttTableSchema.TableName;

    private static string Named(int ordinal) => GanttChartContract.TableNameForOrdinal(ordinal);

    [Fact]
    public void The_first_ordinal_is_the_base_name() =>
        Assert.Equal(Base_, Named(1));

    [Fact]
    public void Later_ordinals_append_the_separator_and_the_number()
    {
        Assert.Equal(Base_ + GanttChartContract.OrdinalSeparator + "2", Named(2));
        Assert.Equal(Base_ + GanttChartContract.OrdinalSeparator + "10", Named(10));
    }

    [Theory]
    [InlineData(0)]
    [InlineData(-1)]
    public void An_ordinal_below_one_is_refused(int ordinal) =>
        _ = Assert.Throws<ArgumentOutOfRangeException>(() => GanttChartContract.TableNameForOrdinal(ordinal));

    [Fact]
    public void The_base_name_parses_as_the_first_ordinal()
    {
        Assert.True(GanttChartContract.TryParseTableOrdinal(Base_, out int ordinal));
        Assert.Equal(1, ordinal);
    }

    [Theory]
    [InlineData(2)]
    [InlineData(3)]
    [InlineData(42)]
    public void A_generated_name_round_trips(int ordinal)
    {
        Assert.True(GanttChartContract.TryParseTableOrdinal(Named(ordinal), out int parsed));
        Assert.Equal(ordinal, parsed);
    }

    [Fact]
    public void A_chart_suffixed_name_is_a_data_table()
    {
        Assert.True(GanttChartContract.IsDataTableName(Named(2)));
        Assert.True(GanttChartContract.IsDataTableNameExact(Named(2)));
    }

    [Fact]
    public void A_case_variant_is_found_by_lookup_but_not_owned_by_the_exact_rule()
    {
        string variant = Named(2).ToUpperInvariant();

        Assert.True(GanttChartContract.IsDataTableName(variant));
        Assert.False(GanttChartContract.IsDataTableNameExact(variant));
    }

    [Theory]
    [InlineData("_0")]
    [InlineData("_1")]
    [InlineData("_02")]
    [InlineData("_")]
    [InlineData("_2a")]
    [InlineData("_+2")]
    [InlineData("_-2")]
    [InlineData("_ 2")]
    [InlineData("2")]
    [InlineData("2x")]
    [InlineData("_99999999999999999999")]
    [InlineData(" ")]
    [InlineData(" _2")]
    public void A_name_outside_the_scheme_is_not_a_data_table(string suffix)
    {
        string candidate = Base_ + suffix;

        Assert.False(GanttChartContract.IsDataTableName(candidate));
        Assert.False(GanttChartContract.IsDataTableNameExact(candidate));
        Assert.False(GanttChartContract.TryParseTableOrdinal(candidate, out int ordinal));
        Assert.Equal(0, ordinal);
    }

    /// <summary>
    /// A bare digit is what Excel appends to a duplicated sheet's table. The add-in must
    /// not read it as a chart, or a user's own copy would be silently adopted.
    /// </summary>
    [Fact]
    public void Excels_own_copied_table_name_stays_foreign() =>
        Assert.False(GanttChartContract.IsDataTableName(Base_ + "2"));

    [Fact]
    public void The_first_free_name_of_an_empty_workbook_is_the_base_name() =>
        Assert.Equal(Base_, GanttChartContract.NextFreeTableName([]));

    [Fact]
    public void The_next_free_name_follows_a_used_base_name() =>
        Assert.Equal(Named(2), GanttChartContract.NextFreeTableName([Base_]));

    [Fact]
    public void The_next_free_name_skips_a_used_successor() =>
        Assert.Equal(Named(3), GanttChartContract.NextFreeTableName([Base_, Named(2)]));

    [Fact]
    public void The_next_free_name_reclaims_a_gap() =>
        Assert.Equal(Named(2), GanttChartContract.NextFreeTableName([Base_, Named(3)]));

    [Fact]
    public void The_next_free_name_treats_a_case_variant_as_used() =>
        Assert.Equal(Named(2), GanttChartContract.NextFreeTableName([Base_.ToUpperInvariant()]));

    [Fact]
    public void A_foreign_table_neither_consumes_a_name_nor_blocks_one() =>
        Assert.Equal(Named(2), GanttChartContract.NextFreeTableName([Base_, "SomeOtherTable"]));

    [Fact]
    public void A_null_entry_is_ignored() =>
        Assert.Equal(Named(2), GanttChartContract.NextFreeTableName([null, Base_]));

    [Fact]
    public void A_null_sequence_is_refused() =>
        _ = Assert.Throws<ArgumentNullException>(() =>
            GanttChartContract.NextFreeTableName(null!));
}
