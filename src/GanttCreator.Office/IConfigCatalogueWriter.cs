using GanttCreator.Core;

namespace GanttCreator.Office;

/// <summary>
/// Why a catalogue-write attempt refused to touch the workbook.
/// </summary>
/// <remarks>
/// Every refusal is a typed, expected outcome — routine, not an exception
/// (docs/02-ARCHITECTURE.md "Error handling"). Unexpected COM failures are
/// not refusals and propagate to the command boundary.
/// </remarks>
public enum ConfigWriteRefusalReason
{
    /// <summary>The Excel application object or the active workbook was absent.</summary>
    NoActiveWorkbook = 0,

    /// <summary>
    /// No <c>_GanttCreatorConfig</c> worksheet exists; catalogues are
    /// materialised during initialise (run Initialise sheet first).
    /// </summary>
    ConfigSheetMissing = 1,

    /// <summary>The configuration worksheet or the workbook structure is protected;
    /// nothing was written.
    /// </summary>
    TargetProtected = 2,

    /// <summary>
    /// A per-chart settings write named the default chart, whose settings are the global
    /// <c>tblGanttSettings</c> rows. The caller must use <see cref="IConfigCatalogueWriter.WriteSettings"/>.
    /// </summary>
    DefaultChartUsesGlobals = 6,
    /// <summary>Existing configuration content could not be preserved safely.</summary>
    CataloguePreservationInvalid = 3,

    /// <summary>The theme request failed <see cref="ThemeEditRequest.TryValidate"/>; nothing was written.</summary>
    ThemeValidationFailed = 5,
    /// <summary>
    /// The host refused a table write partway through the five-table sequence.
    /// Every table this call had already written was restored to its prior
    /// state, so this refusal mutated nothing and the workbook needs no repair
    /// pass.
    /// </summary>
    /// <remarks>
    /// A refusal whose own restoration fails is <em>not</em> reported as a
    /// refusal: the no-mutation guarantee would be false, so that case
    /// propagates to the command boundary as an exception instead.
    /// </remarks>
    HostRejected = 4,
}

/// <summary>
/// The typed outcome of one catalogue-write attempt. On a refusal nothing
/// was mutated.
/// </summary>
/// <param name="Succeeded">Whether the catalogues were written.</param>
/// <param name="Refusal">The refusal reason when <paramref name="Succeeded"/> is <see langword="false"/>; otherwise <see langword="null"/>.</param>
public sealed record ConfigWriteOutcome(
    bool Succeeded,
    ConfigWriteRefusalReason? Refusal)
{
    /// <summary>
    /// Whether the call actually wrote anything.
    /// </summary>
    /// <remarks>
    /// <see cref="IConfigCatalogueWriter.UpgradeAdditiveSchema"/> is idempotent: a workbook already at the current
    /// version is a success that writes nothing. Without this flag the repairer counted that
    /// success as "1 repaired" and told the user a change had been made when none had —
    /// owner report 2026-11-27, where the sentence overstated a no-op.
    /// </remarks>
    public bool Changed { get; init; } = Succeeded;

    /// <summary>
    /// Creates a success outcome that wrote something.
    /// </summary>
    /// <returns>The success outcome.</returns>
    public static ConfigWriteOutcome Ok() => new(true, null);

    /// <summary>
    /// Creates a success outcome for a call that was already at the requested state, so it
    /// wrote nothing.
    /// </summary>
    /// <returns>The success outcome with <see cref="Changed"/> clear.</returns>
    public static ConfigWriteOutcome OkWithoutChanges() => new(true, null) { Changed = false };

    /// <summary>
    /// Creates a refusal outcome. Nothing was mutated.
    /// </summary>
    /// <param name="refusal">Why nothing was written.</param>
    /// <returns>The refusal outcome.</returns>
    public static ConfigWriteOutcome Refused(ConfigWriteRefusalReason refusal) =>
        new(false, refusal);
}

/// <summary>
/// Narrow port over the catalogue-write operation: materialises the
/// code-owned configuration catalogues (ADR-0007 D2) as Excel tables on the
/// <c>_GanttCreatorConfig</c> worksheet, preserving user-authored rows
/// (ADR-0007 D4). Called by the workbook initialiser and by the R2.10
/// repair workflow.
/// </summary>
/// <remarks>
/// <para>
/// The surface is deliberately primitive — no interop type crosses the port —
/// so the AddIn compilation never names
/// <c>Microsoft.Office.Interop.Excel</c> (the CS0433 duplicate-type hazard
/// documented on <see cref="IExcelApplicationAdapter"/>).
/// </para>
/// <para>
/// The port writes only catalogue rows on the configuration worksheet. It
/// never writes schedule data, never creates a second helper sheet, and
/// never touches the visible worksheet.
/// </para>
/// </remarks>
public interface IConfigCatalogueWriter
{
    /// <summary>
    /// Materialises (or regenerates) the five catalogue tables on the active
    /// workbook's <c>_GanttCreatorConfig</c> worksheet.
    /// </summary>
    /// <returns>
    /// The typed outcome. On a refusal nothing was mutated.
    /// </returns>
    ConfigWriteOutcome Write();

    /// <summary>
    /// Writes only the settings table with the supplied values, preserving
    /// all other catalogue tables and user content untouched.
    /// </summary>
    /// <param name="settings">The key/value pairs to write.</param>
    /// <returns>The typed outcome. On a refusal nothing was mutated.</returns>
    ConfigWriteOutcome WriteSettings(IReadOnlyDictionary<string, string> settings);

    /// <summary>
    /// Writes one chart's override rows to <c>tblGanttChartSettings</c>, preserving every
    /// other chart's rows and every one of this chart's rows the call does not name
    /// (ADR-0078 D7).
    /// </summary>
    /// <param name="chartId">The chart whose overrides are written. The default chart is refused.</param>
    /// <param name="settings">
    /// The approved setting keys this call changes. A <see langword="null"/> value clears that
    /// key's override, so the read falls back to the global value; a non-null value stores the
    /// override. An <b>empty</b> map is the "this chart has no overrides" write — the orphan
    /// pruner's and the duplicate preparation's shape — and removes every row the chart owns.
    /// </param>
    /// <returns>The typed outcome. On a refusal nothing was mutated.</returns>
    /// <remarks>
    /// <para>
    /// Only the named keys are written, so a plot-date edit cannot drop the size overrides beside
    /// it: a ribbon command writes the group it edited, exactly as <see cref="WriteSettings"/>
    /// writes the keys it was given and preserves the rest (ADR-0007 D4). A <b>growing</b> row set
    /// is written in place by resizing the table, because regenerating it would delete and re-add
    /// the <c>ListObject</c> and refocus the ribbon on every edit (ADR-0007 D4a).
    /// </para>
    /// <para>
    /// The table is created on the first override and is never part of the additive schema
    /// upgrade, so a version-31 workbook that uses no overrides is not restructured. The
    /// default chart's writes stay in the global settings rows.
    /// </para>
    /// </remarks>
    ConfigWriteOutcome WriteChartSettings(
        GanttChartId chartId,
        IReadOnlyDictionary<string, string?> settings);

    /// <summary>
    /// Applies the additive one-step settings upgrade (ADR-0073): appends the
    /// missing approved settings rows with their defaults, preserves every
    /// present value, and rewrites the schema version and catalogue hash. Only
    /// <c>tblGanttSettings</c> and <c>tblGanttConfig</c> are written, so
    /// <c>tblGanttMetrics</c> and <c>tblGanttStyles</c> keep the user's edits.
    /// </summary>
    /// <returns>The typed outcome. On a refusal nothing was mutated.</returns>
    ConfigWriteOutcome UpgradeAdditiveSchema();

    /// <summary>
    /// Applies a validated R5.6 theme edit: built-in style rows plus the
    /// editable metric tokens. User-authored style rows are preserved; other
    /// tables are untouched. The request must already pass
    /// <see cref="ThemeEditRequest.TryValidate"/>; an invalid request is
    /// reported as <see cref="ConfigWriteRefusalReason.ThemeValidationFailed"/>.
    /// </summary>
    /// <param name="request">The validated theme edit.</param>
    /// <returns>The typed outcome. On a refusal nothing was mutated.</returns>
    ConfigWriteOutcome WriteTheme(ThemeEditRequest request);
}
