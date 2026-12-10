using GanttCreator.Core;

namespace GanttCreator.Office;

/// <summary>
/// Why a catalogue-read attempt refused to return the workbook state.
/// </summary>
/// <remarks>
/// Every refusal is a typed, expected outcome — routine, not an exception
/// (docs/02-ARCHITECTURE.md "Error handling"). Unexpected COM failures are
/// not refusals and propagate to the command boundary.
/// </remarks>
public enum ConfigReadRefusalReason
{
    /// <summary>The Excel application object or the active workbook was absent.</summary>
    NoActiveWorkbook = 0,

    /// <summary>No <c>_GanttCreatorConfig</c> worksheet exists (run Initialise sheet first).</summary>
    ConfigSheetMissing = 1,

    /// <summary>An expected catalogue table was not found on the configuration worksheet.</summary>
    TableMissing = 2,

    /// <summary>A catalogue table's headers do not match the contract (ADR-0007 D7).</summary>
    HeaderMismatch = 3,

    /// <summary>A catalogue table's body-row count does not match the contract.</summary>
    RowCountMismatch = 4,

    /// <summary>
    /// A regenerated table's content drifts from the code-owned catalogue
    /// (types, styles, metrics, settings, or config metadata).
    /// </summary>
    CatalogueMismatch = 5,

    /// <summary>
    /// The stored schema version or catalogue hash drifts from the
    /// code-owned catalogue (ADR-0007 D6).
    /// </summary>
    CatalogueHashMismatch = 6,

    /// <summary>
    /// A value is outside its valid range or not a permitted setting value.
    /// </summary>
    ValueOutOfRange = 7,

    /// <summary>A style colour is not uppercase <c>#RRGGBB</c>.</summary>
    BadColourFormat = 8,
}

/// <summary>
/// The unvalidated schema facts an additive-repair decision needs (ADR-0073).
/// </summary>
/// <param name="StoredVersion">The version stored on <c>tblGanttConfig</c>.</param>
/// <param name="SettingsKeys">The stored <c>tblGanttSettings</c> keys, in body order.</param>
public sealed record ConfigSchemaObservation(
    int StoredVersion,
    IReadOnlyList<string> SettingsKeys);

/// <summary>
/// The typed outcome of one catalogue-read attempt: the workbook ID and the
/// effective settings, or the refusal reason. On a refusal nothing was
/// mutated.
/// </summary>
/// <param name="Succeeded">Whether the catalogues were read and validated.</param>
/// <param name="WorkbookId">
/// The workbook's stable ID from <c>tblGanttConfig</c> on success;
/// <see langword="null"/> on a refusal.
/// </param>
/// <param name="Settings">
/// The effective <c>tblGanttSettings</c> key/value map on success; empty on
/// a refusal.
/// </param>
/// <param name="Styles">The validated named-style capabilities; empty on a refusal.</param>
/// <param name="Metrics">The effective metric DefaultValue map; empty on a refusal.</param>
/// <param name="Refusal">
/// The refusal reason when <paramref name="Succeeded"/> is
/// <see langword="false"/>; otherwise <see langword="null"/>.
/// </param>
public sealed record ConfigReadOutcome(
    bool Succeeded,
    string? WorkbookId,
    IReadOnlyDictionary<string, string> Settings,
    GanttStyleRegistry Styles,
    IReadOnlyDictionary<string, double> Metrics,
    ConfigReadRefusalReason? Refusal)
{
    private static readonly IReadOnlyDictionary<string, string> _emptySettings =
        new Dictionary<string, string>();
    private static readonly GanttStyleRegistry _emptyStyles = GanttStyleRegistry.Empty;
    private static readonly IReadOnlyDictionary<string, double> _emptyMetrics =
        new Dictionary<string, double>();
    private static readonly IReadOnlyDictionary<GanttChartId, IReadOnlyDictionary<string, string>>
        _emptyChartSettings =
            new Dictionary<GanttChartId, IReadOnlyDictionary<string, string>>();

    /// <summary>
    /// The per-chart setting overrides read from <c>tblGanttChartSettings</c>, keyed by chart.
    /// </summary>
    /// <remarks>
    /// Empty when the workbook has no override table (the version-31 shape) or when the read
    /// refused. The table is optional by contract: an absent table means "no overrides", so
    /// it never makes a previously valid workbook unreadable.
    /// </remarks>
    public IReadOnlyDictionary<GanttChartId, IReadOnlyDictionary<string, string>> ChartSettings
    {
        get;
        init;
    } = _emptyChartSettings;

    /// <summary>
    /// The catalogue table the reader attributed a refusal to, or
    /// <see langword="null"/> when the refusal could not be attributed.
    /// </summary>
    /// <remarks>
    /// Diagnostic only and never schedule content. The integrity checker copies this into
    /// the finding's <c>TableName</c> so the integrity plan's classifier
    /// can distinguish an AutoRepair table from a ConfirmRequired one instead of refusing
    /// every attributed fault as unattributed.
    /// </remarks>
    public string? RefusedTable { get; init; }

    /// <summary>
    /// The effective settings for one chart: its overrides over the workbook globals.
    /// </summary>
    /// <param name="chartId">
    /// The chart whose settings are wanted, or <see langword="null"/> for the globals.
    /// </param>
    /// <returns>The merged settings map; the global instance when nothing overrides it.</returns>
    public IReadOnlyDictionary<string, string> SettingsFor(GanttChartId? chartId) =>
        GanttChartSettingsOverlay.Resolve(Settings, ChartSettings, chartId);

    /// <summary>
    /// Creates a success outcome.
    /// </summary>
    /// <param name="workbookId">The workbook's stable ID.</param>
    /// <param name="settings">The effective settings key/value map.</param>
    /// <param name="styles">The validated named-style capabilities.</param>
    /// <param name="metrics">The effective metric DefaultValue map.</param>
    /// <returns>The success outcome.</returns>
    public static ConfigReadOutcome Ok(
        string workbookId,
        IReadOnlyDictionary<string, string> settings,
        GanttStyleRegistry styles,
        IReadOnlyDictionary<string, double> metrics) =>
        new(true, workbookId, settings, styles, metrics, null);

    /// <summary>
    /// Creates a refusal outcome. Nothing was mutated.
    /// </summary>
    /// <param name="refusal">Why nothing was returned.</param>
    /// <param name="refusedTable">The catalogue table the reader attributed the refusal to, or null.</param>
    /// <returns>The refusal outcome.</returns>
    public static ConfigReadOutcome Refused(
        ConfigReadRefusalReason refusal,
        string? refusedTable = null) =>
        new(false, null, _emptySettings, _emptyStyles, _emptyMetrics, refusal)
        {
            RefusedTable = refusedTable,
        };
}

/// <summary>
/// Narrow port over the catalogue-read operation: bulk-reads the five required
/// catalogue tables (and the optional per-chart override table) on the
/// <c>_GanttCreatorConfig</c> worksheet via <c>Value2</c> and validates them
/// against the code-owned Core catalogue (ADR-0007 D6, ADR-0078 D7). Read-only:
/// never writes cells or changes application state.
/// </summary>
/// <remarks>
/// The surface is deliberately primitive — no interop type crosses the port —
/// so the AddIn compilation never names
/// <c>Microsoft.Office.Interop.Excel</c> (the CS0433 duplicate-type hazard
/// documented on <see cref="IExcelApplicationAdapter"/>).
/// </remarks>
public interface IConfigCatalogueReader
{
    /// <summary>
    /// Reads and validates every catalogue table on the active workbook's
    /// <c>_GanttCreatorConfig</c> worksheet.
    /// </summary>
    /// <returns>
    /// The typed outcome: the workbook ID and settings on success, or the
    /// refusal reason. On a refusal nothing was mutated.
    /// </returns>
    ConfigReadOutcome Read();

    /// <summary>
    /// Reads the stored schema version and settings keys without validating the
    /// catalogue, so the integrity checker can decide whether an older schema is
    /// an additive settings-only bump (ADR-0073). Read-only.
    /// </summary>
    /// <returns>
    /// The observation, or <see langword="null"/> when a table the decision needs
    /// is missing, header-damaged, or has a changed types/metrics row count. A
    /// null keeps the checker on the confirmation-required structural path.
    /// </returns>
    ConfigSchemaObservation? ObserveSchema();
}
