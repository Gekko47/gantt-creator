using System.Globalization;

namespace GanttCreator.Core.ConfigIntegrity;
/// <summary>The deterministic integrity conditions detected during configuration repair.</summary>
public enum ConfigIntegrityFindingKind
{
    /// <summary>The configuration worksheet is absent.</summary>
    ConfigSheetMissing = 0,

    /// <summary>The configuration worksheet is not VeryHidden.</summary>
    WrongVisibility = 1,

    /// <summary>A required code-owned catalogue table is absent.</summary>
    CatalogueTableMissing = 2,

    /// <summary>A catalogue table has invalid structure or content.</summary>
    CatalogueTableCorrupt = 3,

    /// <summary>The stored catalogue hash does not match the current catalogue.</summary>
    CatalogueHashMismatch = 4,

    /// <summary>The workbook schema is older than the running add-in.</summary>
    SchemaVersionOlder = 5,

    /// <summary>The workbook schema is newer than the running add-in.</summary>
    SchemaVersionNewer = 6,

    /// <summary>The stored plot anchor differs from the live table-derived anchor.</summary>
    PlotAnchorDisagreement = 7,

    /// <summary>The TypeOptions name or its target is missing or invalid.</summary>
    TypeOptionsMissing = 8,

    /// <summary>Visible row IDs need repair.</summary>
    IdentityDamage = 9,

    /// <summary>A second helper worksheet exists.</summary>
    SecondHelperSheet = 10,

    /// <summary>Schedule data exists on the configuration worksheet.</summary>
    ScheduleDataOnConfig = 11,

    /// <summary>A user style row could not be parsed and was quarantined.</summary>
    UserStyleQuarantined = 12,

    /// <summary>The damage class is not recognised by the running add-in.</summary>
    Unknown = 13,

    /// <summary>The Gantt data table sits on a worksheet without the standard label.</summary>
    DataTableOnUnexpectedSheet = 14,

    /// <summary>The Gantt data table carries columns the schema does not define.</summary>
    ExtraTableColumns = 15,

    /// <summary>The Gantt data table starts somewhere other than the contract origin.</summary>
    TableOffContractOrigin = 16,

    /// <summary>
    /// A shape named like one the add-in creates cannot be proved owned by its tag.
    /// </summary>
    OwnedShapeWithoutValidTag = 17,

    /// <summary>
    /// The workbook schema is one version older and the only change is appended
    /// settings keys, so it can be repaired in place (ADR-0073).
    /// </summary>
    SchemaVersionOlderAdditive = 18,

    /// <summary>
    /// Per-chart settings rows name a chart id no worksheet carries (ADR-0078 D11).
    /// </summary>
    /// <remarks>
    /// Reported, never pruned automatically: the rows may describe a chart the user is about to
    /// restore, and deleting them is a decision the owner ruling reserves for confirmation
    /// (ADR-0008). Appended at 19 so the existing finding order is unchanged.
    /// </remarks>
    OrphanChartSettings = 19,

    /// <summary>
    /// Two worksheets carry the same non-default chart identity, so the sheet is a native
    /// "Move or Copy" duplicate (ADR-0078 D9).
    /// </summary>
    /// <remarks>
    /// Only the add-in writes this name and the Duplicate command always writes a fresh id, so a
    /// shared id can only come from the user copying the sheet by hand. Repair assigns the copy a
    /// fresh id and the next free contract table name, which is what makes the copy a chart the
    /// add-in can resolve (D1). Confirmation is required because the repair renames a table the user
    /// created; the rename preserves every row.
    /// </remarks>
    ChartIdAmbiguous = 20,

    /// <summary>
    /// A shape is a strictly proven copy of a unique, provably owned survivor (ADR-0019
    /// amendment 2026-12-09, Option C).
    /// </summary>
    /// <remarks>
    /// Appended at 21 so the existing finding order is unchanged. This kind is distinct from
    /// <see cref="OwnedShapeWithoutValidTag"/>: only the narrow cross-shape duplicate proof in
    /// <see cref="ShapeOwnershipClassifier"/> produces it, a shape that cannot pass that proof
    /// keeps the report-only finding, and the repair command deletes this kind through the
    /// duplicate-deletion port after the R2.10 confirmation.
    /// </remarks>
    OwnedShapeDuplicate = 21,
}

/// <summary>The safe-repair classification for one integrity finding.</summary>
public enum ConfigRepairClassification
{
    /// <summary>The finding is add-in-owned and loss-free to repair automatically.</summary>
    AutoRepair = 0,

    /// <summary>The finding may touch user-authored data and requires confirmation.</summary>
    ConfirmRequired = 1,

    /// <summary>The finding is unsafe, unsupported, or unknown and must not be changed.</summary>
    Refuse = 2,

    /// <summary>
    /// The finding is a strictly proven duplicate shape, repaired by a dedicated non-configuration
    /// step after the same R2.10 confirmation (ADR-0011 amendment 2026-12-09).
    /// </summary>
    /// <remarks>
    /// Appended, never renumbered. A <see cref="Repairable"/> finding does not block the
    /// configuration repair and is not a configuration rewrite: the repairer ignores the kind and
    /// the command deletes the duplicate through the shape-deletion port. It is deliberately not a
    /// second <see cref="ConfirmRequired"/> member, because the step that repairs it is not the
    /// configuration repairer.
    /// </remarks>
    Repairable = 3,
}

/// <summary>
/// Builds the Ribbon-visible detail for a schema-version mismatch (R4.7C D6,
/// ADR-0029 D6).
/// </summary>
/// <remarks>
/// <para>
/// A structural mismatch is <em>reported</em>: the message has to tell the analyst
/// what to do rather than imply that something will be fixed silently. A generic
/// "catalogue mismatch" string is not actionable — it does not say which version
/// the workbook carries, which the add-in expects, or which action repairs it.
/// </para>
/// <para>
/// The remedy is the reachable command: <b>Repair</b>. Initialise is not available
/// in the current flow, so naming it would send the user to a dead end. An additive
/// one-step settings bump is repaired automatically before this message is built
/// (ADR-0073); this text is for the structural case that still needs confirmation.
/// </para>
/// </remarks>
public static class SchemaVersionMismatchMessage
{
    /// <summary>
    /// Builds the detail text for a workbook whose stored schema version differs
    /// from the running add-in's.
    /// </summary>
    /// <param name="workbookVersion">The version stored on the workbook.</param>
    /// <param name="expectedVersion">The version the running add-in requires.</param>
    /// <returns>The actionable, Ribbon-visible detail.</returns>
    /// <exception cref="ArgumentOutOfRangeException">
    /// Thrown when either version is not positive. A non-positive version is not a
    /// version this builder can describe, and rendering "version 0" would be less
    /// honest than refusing.
    /// </exception>
    public static string Build(int workbookVersion, int expectedVersion)
    {
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(workbookVersion);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(expectedVersion);

        // Invariant culture: the version numbers are the only interpolations, but
        // a rendered message must not vary with the analyst's locale digits.
        return string.Create(
            CultureInfo.InvariantCulture,
            $"This workbook uses Gantt schema version {workbookVersion}, but this version of Gantt Creator requires version {expectedVersion}. Run Repair on the Gantt Creator tab to upgrade it in place; Repair asks for confirmation before it rewrites anything.");
    }
}

/// <summary>One immutable configuration-integrity finding.</summary>
/// <param name="Kind">The detected damage class.</param>
/// <param name="Detail">A non-sensitive diagnostic detail; it must not contain schedule content.</param>
/// <param name="TableName">The affected configuration table, when applicable.</param>
/// <param name="RowNumber">The affected visible-table row, when applicable.</param>
/// <param name="ShapeName">
/// The exact worksheet shape name the finding is about, when applicable. The name alone never
/// identifies a shape for exclusion: the host preserves a custom name through copy/paste, so
/// several shapes can share it.
/// </param>
/// <param name="ShapeCollectionIndex">
/// The shape's 1-based position in the worksheet's collection, when applicable. R9.4 excludes a
/// proven duplicate's report-only finding by this exact index, never by name and never by parsing
/// <paramref name="Detail"/>.
/// </param>
public sealed record ConfigIntegrityFinding(
    ConfigIntegrityFindingKind Kind,
    string Detail,
    string? TableName = null,
    int? RowNumber = null,
    string? ShapeName = null,
    int? ShapeCollectionIndex = null
);

/// <summary>The immutable, deterministic repair plan derived from findings.</summary>
/// <param name="Findings">All findings in deterministic order.</param>
public sealed record ConfigIntegrityPlan(IReadOnlyList<ConfigIntegrityFinding> Findings)
{
    private static readonly IReadOnlyList<ConfigIntegrityFinding> _emptyFindings = [];

    /// <summary>Gets findings classified for automatic repair.</summary>
    public IReadOnlyList<ConfigIntegrityFinding> AutoRepairFindings => Classify(ConfigRepairClassification.AutoRepair);

    /// <summary>Gets findings that require confirmation.</summary>
    public IReadOnlyList<ConfigIntegrityFinding> ConfirmRequiredFindings => Classify(ConfigRepairClassification.ConfirmRequired);

    /// <summary>Gets findings that must be refused.</summary>
    public IReadOnlyList<ConfigIntegrityFinding> RefusedFindings => Classify(ConfigRepairClassification.Refuse);

    /// <summary>Gets findings a dedicated non-configuration step repairs (proven duplicate shapes).</summary>
    public IReadOnlyList<ConfigIntegrityFinding> RepairableFindings =>
        Classify(ConfigRepairClassification.Repairable);

    /// <summary>Gets findings representing user style rows that were quarantined.</summary>
    public IReadOnlyList<ConfigIntegrityFinding> QuarantinedFindings =>
        [.. Findings.Where(finding => finding.Kind == ConfigIntegrityFindingKind.UserStyleQuarantined)];

    /// <summary>Creates an empty plan.</summary>
    /// <returns>The empty deterministic plan.</returns>
    public static ConfigIntegrityPlan Empty() => new(_emptyFindings);

    /// <summary>Builds a stable plan from findings, sorting by the explicit stable key.</summary>
    /// <param name="findings">The findings to classify.</param>
    /// <returns>The immutable plan.</returns>
    /// <exception cref="ArgumentNullException">Thrown when <paramref name="findings"/> is null.</exception>
    public static ConfigIntegrityPlan Build(IEnumerable<ConfigIntegrityFinding> findings)
    {
        ArgumentNullException.ThrowIfNull(findings);
        ConfigIntegrityFinding[] ordered =
        [
            .. findings
                .OrderBy(finding => finding.Kind)
                .ThenBy(finding => finding.TableName, StringComparer.Ordinal)
                .ThenBy(finding => finding.RowNumber ?? int.MaxValue)
                .ThenBy(finding => finding.Detail, StringComparer.Ordinal),
        ];
        return new ConfigIntegrityPlan(ordered);
    }

    /// <summary>Classifies one finding using ADR-0011's safe-repair boundary.</summary>
    /// <param name="finding">The finding to classify.</param>
    /// <returns>The classification for <paramref name="finding"/>.</returns>
    /// <exception cref="ArgumentNullException">Thrown when <paramref name="finding"/> is null.</exception>
    public static ConfigRepairClassification Classify(ConfigIntegrityFinding finding)
    {
        ArgumentNullException.ThrowIfNull(finding);
        return finding.Kind switch
        {
            ConfigIntegrityFindingKind.WrongVisibility => ConfigRepairClassification.AutoRepair,
            ConfigIntegrityFindingKind.CatalogueTableMissing
                when finding.TableName is GanttCatalogues.TypesTableName or GanttCatalogues.MetricsTableName =>
                ConfigRepairClassification.AutoRepair,
            ConfigIntegrityFindingKind.CatalogueTableCorrupt
                when finding.TableName is GanttCatalogues.TypesTableName or GanttCatalogues.MetricsTableName =>
                ConfigRepairClassification.AutoRepair,
            ConfigIntegrityFindingKind.CatalogueHashMismatch
            or ConfigIntegrityFindingKind.PlotAnchorDisagreement
            or ConfigIntegrityFindingKind.TypeOptionsMissing => ConfigRepairClassification.AutoRepair,
            ConfigIntegrityFindingKind.SchemaVersionOlderAdditive => ConfigRepairClassification.AutoRepair,
            ConfigIntegrityFindingKind.SchemaVersionOlder or ConfigIntegrityFindingKind.IdentityDamage =>
                ConfigRepairClassification.ConfirmRequired,
            ConfigIntegrityFindingKind.CatalogueTableMissing when finding.TableName == GanttCatalogues.StylesTableName =>
                ConfigRepairClassification.ConfirmRequired,
            ConfigIntegrityFindingKind.CatalogueTableCorrupt when finding.TableName == GanttCatalogues.StylesTableName =>
                ConfigRepairClassification.ConfirmRequired,
            // Settings, per-chart settings, and add-in metadata are code-owned tables the
            // repairer regenerates, but they are not in the auto-repair set. A named fault
            // here stays confirmation-required, which is what the unattributed arm below
            // already did; naming them keeps that behaviour now that the reader attributes
            // the table, instead of falling through to the refuse default.
            ConfigIntegrityFindingKind.CatalogueTableCorrupt
                when finding.TableName is GanttCatalogues.SettingsTableName
                    or GanttCatalogues.ChartSettingsTableName
                    or GanttCatalogues.ConfigTableName =>
                ConfigRepairClassification.ConfirmRequired,
            // A catalogue-table fault the reader could not attribute to a table. The
            // reader's outcome carries only the REASON - "RowCountMismatch" - so this arm
            // cannot assume the fault is in one of the code-owned tables. Refusing
            // outright was worse: Fix became a silent no-op, which stranded every
            // workbook upgraded across a metric-token addition. The owner's 2026-11-21
            // log shows five consecutive `config refused=RowCountMismatch` and a
            // recreated sheet, because Repair never ran. Confirmation is the honest
            // middle: the catalogue writer regenerates every table from the code-owned
            // definitions and preserves user style rows by key, so the repair is safe,
            // but the user is told it may touch their own styles.
            ConfigIntegrityFindingKind.CatalogueTableCorrupt when finding.TableName is null =>
                ConfigRepairClassification.ConfirmRequired,
            // R9.4 Option C (ADR-0011 amendment 2026-12-09): a strictly proven duplicate is
            // repaired by the shape-deletion step, not by the configuration repairer, and it
            // must not refuse the plan. Every other ownership finding keeps the refuse arm below.
            ConfigIntegrityFindingKind.OwnedShapeDuplicate => ConfigRepairClassification.Repairable,
            // IDE0072 requires every remaining enum member to be named here, so
            // this arm restates the default rather than being the only place the
            // rule is written. Mutation testing flags the alternatives that turn
            // these `or`s into `and`s as survivors because both spellings reach the
            // same `_` arm: they are equivalent mutants, not missing tests.
            ConfigIntegrityFindingKind.SchemaVersionNewer
            or ConfigIntegrityFindingKind.ConfigSheetMissing
            or ConfigIntegrityFindingKind.SecondHelperSheet
            or ConfigIntegrityFindingKind.ScheduleDataOnConfig
            or ConfigIntegrityFindingKind.DataTableOnUnexpectedSheet
            or ConfigIntegrityFindingKind.ExtraTableColumns
            or ConfigIntegrityFindingKind.TableOffContractOrigin
            or ConfigIntegrityFindingKind.OwnedShapeWithoutValidTag
            or ConfigIntegrityFindingKind.Unknown => ConfigRepairClassification.Refuse,
            ConfigIntegrityFindingKind.UserStyleQuarantined
            or ConfigIntegrityFindingKind.OrphanChartSettings
            or ConfigIntegrityFindingKind.ChartIdAmbiguous => ConfigRepairClassification.ConfirmRequired,
            _ => ConfigRepairClassification.Refuse,
        };
    }

    private ConfigIntegrityFinding[] Classify(ConfigRepairClassification classification) =>
        [.. Findings.Where(finding => Classify(finding) == classification)];
}
