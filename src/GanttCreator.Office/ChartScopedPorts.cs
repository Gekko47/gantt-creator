using GanttCreator.Core;

namespace GanttCreator.Office;

/// <summary>
/// Presents one chart's table read through the plain <see cref="IGanttTableReader"/> the
/// composition already consumes (ADR-0078 D10).
/// </summary>
/// <remarks>
/// <para>
/// <b>Both members are scoped.</b> The wrapper exists because a caller can hold an
/// <see cref="IGanttTableReader"/> and read a whole table, one chart's rows, or both; a wrapper that
/// scoped only <see cref="Read()"/> would carry a first-chart row read into the export path, which
/// is exactly the defect plan §13.2 corrected before reuse.
/// </para>
/// <para>
/// The chart is a constructor fact rather than a per-call argument, so a consumer cannot forget it:
/// constructing the wrapper is the act of naming the chart.
/// </para>
/// </remarks>
/// <param name="reader">The reader that performs the reads.</param>
/// <param name="chart">The chart every read is for.</param>
public sealed class ChartScopedTableReader(
    IGanttTableReader reader,
    GanttChartRef chart) : IGanttTableReader
{
    private readonly IGanttTableReader _reader = reader ?? throw new ArgumentNullException(nameof(reader));
    private readonly GanttChartRef _chart = chart ?? throw new ArgumentNullException(nameof(chart));

    /// <summary>
    /// Reads this chart's every body row. The chart is the one this wrapper was built with, so a
    /// caller that holds no chart of its own still names one.
    /// </summary>
    /// <returns>The typed read outcome for this chart.</returns>
    public GanttTableReadOutcome Read() => _reader.Read(_chart);

    /// <summary>
    /// Reads the specified body rows of this chart.
    /// </summary>
    /// <param name="rowNumbers">The one-based body-row indexes to read, in ascending order.</param>
    /// <returns>The typed read outcome for this chart.</returns>
    public GanttTableReadOutcome Read(IReadOnlyList<int> rowNumbers)
    {
        ArgumentNullException.ThrowIfNull(rowNumbers);
        return _reader.Read(_chart, rowNumbers);
    }

    /// <inheritdoc />
    public GanttTableReadOutcome Read(GanttChartRef? chart) => _reader.Read(chart);

    /// <inheritdoc />
    public GanttTableReadOutcome Read(GanttChartRef? chart, IReadOnlyList<int> rowNumbers)
    {
        ArgumentNullException.ThrowIfNull(rowNumbers);
        return _reader.Read(chart, rowNumbers);
    }
}

/// <summary>
/// Presents one chart's effective settings through the plain
/// <see cref="IConfigCatalogueReader"/> the export composition already consumes.
/// </summary>
/// <remarks>
/// Chart presentation keys are per-chart overrides, so the catalogue is read once and its
/// <see cref="ConfigReadOutcome.Settings"/> replaced by
/// <see cref="ConfigReadOutcome.SettingsFor(GanttChartId?)"/>. Styles and metrics are
/// workbook-wide and pass through untouched. Without this, an export on a duplicated chart sized
/// and titled itself from the first chart's globals (owner report 2026-11-30).
/// </remarks>
/// <param name="inner">The catalogue reader that performs the read.</param>
/// <param name="chart">The chart whose settings the caller wants.</param>
public sealed class ChartScopedConfigReader(
    IConfigCatalogueReader inner,
    GanttChartRef chart) : IConfigCatalogueReader
{
    private readonly IConfigCatalogueReader _inner = inner ?? throw new ArgumentNullException(nameof(inner));
    private readonly GanttChartRef _chart = chart ?? throw new ArgumentNullException(nameof(chart));

    /// <inheritdoc />
    public ConfigReadOutcome Read()
    {
        ConfigReadOutcome outcome = _inner.Read();
        return outcome.Succeeded
            ? outcome with { Settings = outcome.SettingsFor(_chart.Id) }
            : outcome;
    }

    /// <inheritdoc />
    public ConfigSchemaObservation? ObserveSchema() => _inner.ObserveSchema();
}

/// <summary>
/// Measures one chart's panel through the plain <see cref="IPanelGridMeasurementPort"/> the export
/// composition already consumes.
/// </summary>
/// <remarks>
/// The port is already chart-aware per call; the wrapper exists so the caller cannot supply
/// <see langword="null"/> and silently measure the workbook's first chart (ADR-0078 D4).
/// </remarks>
/// <param name="inner">The measurement port that performs the read.</param>
/// <param name="chart">The chart whose panel is measured.</param>
public sealed class ChartScopedPanelMeasurement(
    IPanelGridMeasurementPort inner,
    GanttChartRef chart) : IPanelGridMeasurementPort
{
    private readonly IPanelGridMeasurementPort _inner = inner ?? throw new ArgumentNullException(nameof(inner));
    private readonly GanttChartRef _chart = chart ?? throw new ArgumentNullException(nameof(chart));

    /// <inheritdoc />
    public PanelGridOutcome Measure(
        IReadOnlyList<string> includedColumns,
        IReadOnlyList<double>? bodyRowHeightsPt = null,
        GanttChartRef? chart = null) =>
        _inner.Measure(includedColumns, bodyRowHeightsPt, _chart);
}
