using System.Globalization;
using GanttCreator.Core;
using GanttCreator.Core.Logging;
using Microsoft.Office.Interop.Excel;
using Excel = Microsoft.Office.Interop.Excel;

namespace GanttCreator.Office;

/// <summary>
/// Live <see cref="IConfigCatalogueWriter"/> over the Excel application
/// object. Materialises the five code-owned catalogue tables (ADR-0007 D2)
/// on the <c>_GanttCreatorConfig</c> worksheet; preserves user-authored
/// style rows and present setting values on regeneration (ADR-0007 D4).
/// </summary>
/// <param name="application">
/// The Excel application object (for example <c>ExcelDnaUtil.Application</c>), or
/// <see langword="null"/> when the host supplied none (unit tests, non-Excel
/// host). A foreign object fails the interface cast and degrades to the
/// no-active-workbook refusal with no mutation.
/// </param>
/// <param name="protectionGuard">The shared read-only workbook-protection guard.</param>
/// <param name="log">
/// Optional rolling log that receives one redacted evidence record when
/// the host rejects the write (see
/// <see cref="ConfigWriteRefusalReason.HostRejected"/>). Absent (or
/// failed) logging degrades to no record, never to a thrown error.
/// </param>
/// <remarks>
/// <para>
/// COM ownership: every proxy is held in a local and used without chained
/// member expressions, matching <see cref="ExcelWorkbookInitialiser"/>. The
/// <c>internal virtual</c> accessors isolate the COM parameterised
/// properties (indexers and <c>ListObjects.Add</c>), so contract tests can
/// substitute them (CS0855); the real behaviour is exercised by the tagged
/// live-Office integration test.
/// </para>
/// <para>
/// Mutation order (ADR-0007 D4): all read-only checks and the preservation
/// capture first, then per-table delete-and-recreate. <c>tblGanttTypes</c>,
/// <c>tblGanttMetrics</c>, and <c>tblGanttConfig</c> hold no user content
/// and regenerate outright; <c>tblGanttStyles</c> preserves non-built-in
/// rows and <c>tblGanttSettings</c> preserves present values, appending
/// missing defaults. The port writes only on the configuration worksheet —
/// never schedule data, never the visible sheet, never a second helper
/// sheet.
/// </para>
/// </remarks>
public partial class ExcelConfigCatalogueWriter(
    object? application,
    IWorksheetProtectionGuard? protectionGuard = null,
    IRollingLog? log = null) : IConfigCatalogueWriter
{
    private readonly Application? _application = application as Application;
    private readonly IWorksheetProtectionGuard _protectionGuard =
        protectionGuard ?? new ExcelWorksheetProtectionGuard(application);

    // Evidence sink for a host-rejected write. The broad catch in Write()
    // converts the host exception into a typed refusal, and the command
    // boundary logs nothing for a typed refusal — without this record the
    // original error (type, HRESULT, stack) would be discarded and the live
    // failure could not be diagnosed (live defect chain GC-20261009).
    private readonly IRollingLog? _log = log;

    /// <inheritdoc />
    public ConfigWriteOutcome Write()
    {
        Application? application = _application;
        if (application is null)
        {
            return ConfigWriteOutcome.Refused(ConfigWriteRefusalReason.NoActiveWorkbook);
        }

        // Resolve the actual mutation target. The writer mutates only the
        // configuration worksheet, so QueryTarget(config) is the authoritative
        // check: it reports workbook-structure protection and the
        // configuration sheet's own contents protection. Query() would report
        // the *active* sheet, whose protection says nothing about whether this
        // write may proceed, so it is not consulted here.
        Workbook? workbook = application.ActiveWorkbook;
        if (workbook is null)
        {
            return ConfigWriteOutcome.Refused(ConfigWriteRefusalReason.NoActiveWorkbook);
        }

        Sheets sheets = workbook.Sheets;
        Worksheet? config = FindConfigSheet(sheets);
        if (config is null)
        {
            return ConfigWriteOutcome.Refused(ConfigWriteRefusalReason.ConfigSheetMissing);
        }

        ProtectionGuardOutcome protection = _protectionGuard.QueryTarget(config);
        if (protection != ProtectionGuardOutcome.NotProtected)
        {
            return ConfigWriteOutcome.Refused(
                protection == ProtectionGuardOutcome.NoActiveWorkbook
                    ? ConfigWriteRefusalReason.NoActiveWorkbook
                    : ConfigWriteRefusalReason.TargetProtected);
        }

        // Read-only phase: capture the user content the write must preserve
        // (ADR-0007 D4) before any table is touched.
        CataloguePreservation? preservation = ReadPreservation(config);
        if (preservation is null)
        {
            return ConfigWriteOutcome.Refused(ConfigWriteRefusalReason.CataloguePreservationInvalid);
        }

        // Read-only capture of every table's prior state, before the first
        // mutation, so a host failure partway through the sequence can be
        // undone. This is the transactional counterpart of the per-step
        // rollback in ExcelWorkbookInitialiser.
        List<TableSnapshot> snapshots = CapturePriorState(config);

        // The extent each table was written over, recorded as it is written so
        // a rollback can clear the cells of a table that did not exist before
        // (WriteOrReplaceTable writes the cell values before it creates the
        // list object, so a throw can leave cells behind with no table).
        Dictionary<string, Excel.Range> written = new(StringComparer.Ordinal);

        // Mutation phase: per-table delete-and-recreate under one
        // DisplayAlerts save/restore (table deletion prompts).
        bool original = _application!.DisplayAlerts;
        try
        {
            _application.DisplayAlerts = false;
            WriteContractTables(config, preservation, written);
        }
#pragma warning disable CA1031 // Deliberately broad: see the catch body.
        catch (Exception exception)
#pragma warning restore CA1031
        {
            // A host refusal reaching managed code is reported either as a
            // COMException or, when it crosses the interop boundary, as an
            // InvalidOperationException, and the host chooses which. The catch
            // is broad so the rollback runs either way; it is not an
            // ignore-and-continue, because the rollback is the whole point and
            // a failure inside the rollback propagates rather than being
            // swallowed.
            //
            // The evidence record runs BEFORE the rollback: the original
            // exception is about to be discarded in favour of the typed
            // refusal, and a rollback failure would replace it with its own
            // exception — so this is the only point the real cause can be
            // captured. The log write never throws (RollingLog latches its
            // own failures), matching the DiagnosticsService precedent.
            WriteHostRejectedEvidence(exception, written);
            RollBack(config, snapshots, written);
            return ConfigWriteOutcome.Refused(ConfigWriteRefusalReason.HostRejected);
        }
        finally
        {
            _application.DisplayAlerts = original;
        }

        return ConfigWriteOutcome.Ok();
    }

    /// <inheritdoc />
    public ConfigWriteOutcome WriteTheme(ThemeEditRequest request)
    {
        ArgumentNullException.ThrowIfNull(request);
        if (!ThemeEditRequest.TryValidate(request, out _, out _))
        {
            return ConfigWriteOutcome.Refused(ConfigWriteRefusalReason.ThemeValidationFailed);
        }

        Application? application = _application;
        if (application is null)
        {
            return ConfigWriteOutcome.Refused(ConfigWriteRefusalReason.NoActiveWorkbook);
        }

        Workbook? workbook = application.ActiveWorkbook;
        if (workbook is null)
        {
            return ConfigWriteOutcome.Refused(ConfigWriteRefusalReason.NoActiveWorkbook);
        }

        Sheets sheets = workbook.Sheets;
        Worksheet? config = FindConfigSheet(sheets);
        if (config is null)
        {
            return ConfigWriteOutcome.Refused(ConfigWriteRefusalReason.ConfigSheetMissing);
        }

        ProtectionGuardOutcome protection = _protectionGuard.QueryTarget(config);
        if (protection != ProtectionGuardOutcome.NotProtected)
        {
            return ConfigWriteOutcome.Refused(
                protection == ProtectionGuardOutcome.NoActiveWorkbook
                    ? ConfigWriteRefusalReason.NoActiveWorkbook
                    : ConfigWriteRefusalReason.TargetProtected);
        }

        // Read-only phase first: capture the two themed tables' prior state,
        // plus the Config table's prior state so the hash update can be
        // rolled back on host failure. The call mutates nothing until the
        // mutation phase below.
        ListObject? stylesTable = FindTable(config, GanttCatalogues.StylesTableName);
        ListObject? metricsTable = FindTable(config, GanttCatalogues.MetricsTableName);
        if (stylesTable is null || metricsTable is null)
        {
            return ConfigWriteOutcome.Refused(ConfigWriteRefusalReason.CataloguePreservationInvalid);
        }

        List<TableSnapshot> snapshots = CaptureThemedPriorState(config);

        // Capture Config table's prior state for rollback of the hash update.
        ListObject? configTable = FindTable(config, GanttCatalogues.ConfigTableName);
        snapshots.Add(
            configTable is null
                ? new TableSnapshot(
                    GanttCatalogues.ConfigAnchor,
                    GanttCatalogues.ConfigTableName,
                    false,
                    [],
                    [])
                : new TableSnapshot(
                    GanttCatalogues.ConfigAnchor,
                    GanttCatalogues.ConfigTableName,
                    true,
                    [.. ReadHeaders(configTable)],
                    ReadBodyRows(configTable)));

        CataloguePreservation? preservation = ReadPreservation(config);
        if (preservation is null)
        {
            return ConfigWriteOutcome.Refused(ConfigWriteRefusalReason.CataloguePreservationInvalid);
        }

        List<object?[]> styleRows = BuildThemedStyleRows(request, preservation);
        List<object?[]> metricRows = BuildThemedMetricRows(request);
        List<object?[]> settingRows = BuildThemedSettingRows(request, preservation);
        List<object?[]> configRows = BuildConfigRows(preservation.WorkbookId);
        ListObject? settingsTable = FindTable(config, GanttCatalogues.SettingsTableName);

        Dictionary<string, Excel.Range> written = new(StringComparer.Ordinal);
        bool original = _application!.DisplayAlerts;
        try
        {
            _application.DisplayAlerts = false;
            if (!TryRewriteTableInPlace(
                    stylesTable,
                    GanttCatalogues.StylesAnchor,
                    GanttCatalogues.StylesHeaders,
                    styleRows,
                    formatValueColumnAsText: false))
            {
                _ = WriteOrReplaceTable(
                    config,
                    GanttCatalogues.StylesAnchor,
                    GanttCatalogues.StylesTableName,
                    GanttCatalogues.StylesHeaders,
                    styleRows,
                    written);
            }

            if (!TryRewriteTableInPlace(
                    metricsTable,
                    GanttCatalogues.MetricsAnchor,
                    GanttCatalogues.MetricsHeaders,
                    metricRows,
                    formatValueColumnAsText: false))
            {
                _ = WriteOrReplaceTable(
                    config,
                    GanttCatalogues.MetricsAnchor,
                    GanttCatalogues.MetricsTableName,
                    GanttCatalogues.MetricsHeaders,
                    metricRows,
                    written);
            }

            // The chart-chrome colours are settings, so they are written to
            // the settings table alongside the themed styles and metrics.
            // The unedited settings are preserved from the sheet rather than
            // regenerated: the chart title and the scale the user set must
            // survive a colour change.
            if (!TryRewriteTableInPlace(
                    settingsTable,
                    GanttCatalogues.SettingsAnchor,
                    GanttCatalogues.SettingsHeaders,
                    settingRows,
                    formatValueColumnAsText: true))
            {
                _ = WriteOrReplaceTable(
                    config,
                    GanttCatalogues.SettingsAnchor,
                    GanttCatalogues.SettingsTableName,
                    GanttCatalogues.SettingsHeaders,
                    settingRows,
                    written);
            }

            // Recompute and persist the catalogue hash so the next Read()
            // validates against the updated Styles and Metrics content.
            if (!TryRewriteTableInPlace(
                    configTable,
                    GanttCatalogues.ConfigAnchor,
                    GanttCatalogues.ConfigHeaders,
                    configRows,
                    formatValueColumnAsText: false))
            {
                _ = WriteOrReplaceTable(
                    config,
                    GanttCatalogues.ConfigAnchor,
                    GanttCatalogues.ConfigTableName,
                    GanttCatalogues.ConfigHeaders,
                    configRows,
                    written);
            }
        }
#pragma warning disable CA1031 // Deliberately broad: see the Write catch body.
        catch (Exception exception)
#pragma warning restore CA1031
        {
            WriteHostRejectedEvidence(exception, written);
            RollBack(config, snapshots, written);
            return ConfigWriteOutcome.Refused(ConfigWriteRefusalReason.HostRejected);
        }
        finally
        {
            _application.DisplayAlerts = original;
        }

        return ConfigWriteOutcome.Ok();
    }

    /// <summary>
    /// Writes one redacted evidence record for a host-rejected write: the
    /// exception type, HRESULT, the contract tables whose extents were
    /// recorded before the refusal (in write order — the last name is where
    /// the sequence stopped), and the full exception detail. Without this
    /// record the typed <see cref="ConfigWriteRefusalReason.HostRejected"/>
    /// refusal discards the original failure and the live cause cannot be
    /// diagnosed. A missing or failed log degrades to no record.
    /// </summary>
    /// <param name="exception">The host exception being converted to a refusal.</param>
    /// <param name="written">
    /// The extents recorded before the failure, keyed by contract table name.
    /// </param>
    private void WriteHostRejectedEvidence(
        Exception exception,
        Dictionary<string, Excel.Range> written)
    {
        string progress = string.Join(",", _contractTableNames.Where(written.ContainsKey));
        _log?.Write(
            "CatalogueWriteRejected exception={0} hresult=0x{1:X8} written={2} detail={3}",
            exception.GetType().FullName,
            exception.HResult,
            progress,
            exception);
    }

    /// <inheritdoc />
    public ConfigWriteOutcome WriteSettings(IReadOnlyDictionary<string, string> settings)
    {
        ArgumentNullException.ThrowIfNull(settings);

        Application? application = _application;
        if (application is null)
        {
            return ConfigWriteOutcome.Refused(ConfigWriteRefusalReason.NoActiveWorkbook);
        }

        Workbook? workbook = application.ActiveWorkbook;
        if (workbook is null)
        {
            return ConfigWriteOutcome.Refused(ConfigWriteRefusalReason.NoActiveWorkbook);
        }

        Sheets sheets = workbook.Sheets;
        Worksheet? config = FindConfigSheet(sheets);
        if (config is null)
        {
            return ConfigWriteOutcome.Refused(ConfigWriteRefusalReason.ConfigSheetMissing);
        }

        ProtectionGuardOutcome protection = _protectionGuard.QueryTarget(config);
        if (protection != ProtectionGuardOutcome.NotProtected)
        {
            return ConfigWriteOutcome.Refused(
                protection == ProtectionGuardOutcome.NoActiveWorkbook
                    ? ConfigWriteRefusalReason.NoActiveWorkbook
                    : ConfigWriteRefusalReason.TargetProtected);
        }

        // Read-only phase: capture present values before any mutation so keys
        // outside the supplied update survive (ADR-0007 D4). An absent table
        // contributes nothing and the supplied values fill the approved keys;
        // a corrupt table cannot be preserved safely.
        if (!TryReadKeyValues(config, GanttCatalogues.SettingsTableName, out Dictionary<string, string> existing))
        {
            return ConfigWriteOutcome.Refused(ConfigWriteRefusalReason.CataloguePreservationInvalid);
        }

        Dictionary<string, string> merged = new(existing, StringComparer.Ordinal);
        foreach (KeyValuePair<string, string> entry in settings)
        {
            merged[entry.Key] = entry.Value;
        }

        // Single-table counterpart of the five-table transactional write:
        // capture the settings table's prior state before the first mutation
        // so a host failure partway through is undone, not half-applied.
        ListObject? priorTable = FindTable(config, GanttCatalogues.SettingsTableName);
        TableSnapshot snapshot = priorTable is null
            ? new TableSnapshot(
                GanttCatalogues.SettingsAnchor,
                GanttCatalogues.SettingsTableName,
                false,
                [],
                [])
            : new TableSnapshot(
                GanttCatalogues.SettingsAnchor,
                GanttCatalogues.SettingsTableName,
                true,
                [.. ReadHeaders(priorTable)],
                ReadBodyRows(priorTable));
        List<object?[]> settingRows = BuildSettingRows(merged);
        List<TableSnapshot> snapshots = [snapshot];
        Dictionary<string, Excel.Range> written = new(StringComparer.Ordinal);

        bool original = _application!.DisplayAlerts;
        try
        {
            _application.DisplayAlerts = false;
            if (!TryRewriteTableInPlace(
                    priorTable,
                    GanttCatalogues.SettingsAnchor,
                    GanttCatalogues.SettingsHeaders,
                    settingRows,
                    formatValueColumnAsText: true))
            {
                _ = WriteOrReplaceTable(
                    config,
                    GanttCatalogues.SettingsAnchor,
                    GanttCatalogues.SettingsTableName,
                    GanttCatalogues.SettingsHeaders,
                    settingRows,
                    written);
            }
        }
#pragma warning disable CA1031
        catch (Exception)
#pragma warning restore CA1031
        {
            // Same host-refusal contract as Write: the rollback is the point,
            // and a failure inside it propagates rather than being swallowed.
            RollBack(config, snapshots, written);
            return ConfigWriteOutcome.Refused(ConfigWriteRefusalReason.HostRejected);
        }
        finally
        {
            _application.DisplayAlerts = original;
        }

        return ConfigWriteOutcome.Ok();
    }

    /// <inheritdoc />
    public ConfigWriteOutcome WriteChartSettings(
        GanttChartId chartId,
        IReadOnlyDictionary<string, string?> settings)
    {
        ArgumentNullException.ThrowIfNull(chartId);
        ArgumentNullException.ThrowIfNull(settings);

        if (chartId.IsDefault)
        {
            // The first chart's settings ARE the global rows; a scoped write would create a
            // second answer for the same key and the read would have to prefer one silently.
            return ConfigWriteOutcome.Refused(ConfigWriteRefusalReason.DefaultChartUsesGlobals);
        }

        Application? application = _application;
        if (application is null)
        {
            return ConfigWriteOutcome.Refused(ConfigWriteRefusalReason.NoActiveWorkbook);
        }

        Workbook? workbook = application.ActiveWorkbook;
        if (workbook is null)
        {
            return ConfigWriteOutcome.Refused(ConfigWriteRefusalReason.NoActiveWorkbook);
        }

        Sheets sheets = workbook.Sheets;
        Worksheet? config = FindConfigSheet(sheets);
        if (config is null)
        {
            return ConfigWriteOutcome.Refused(ConfigWriteRefusalReason.ConfigSheetMissing);
        }

        ProtectionGuardOutcome protection = _protectionGuard.QueryTarget(config);
        if (protection != ProtectionGuardOutcome.NotProtected)
        {
            return ConfigWriteOutcome.Refused(
                protection == ProtectionGuardOutcome.NoActiveWorkbook
                    ? ConfigWriteRefusalReason.NoActiveWorkbook
                    : ConfigWriteRefusalReason.TargetProtected);
        }

        // Read-only phase: every existing row, so another chart's overrides survive. A row
        // this table cannot represent is damage, and refusing beats silently dropping it.
        ListObject? priorTable = FindTable(config, GanttCatalogues.ChartSettingsTableName);
        List<(string ChartId, string Key, string Value)> rows = [];
        if (priorTable is not null)
        {
            foreach (object?[] row in ReadBodyRows(priorTable))
            {
                if (row.Length < GanttCatalogues.ChartSettingsHeaders.Length
                    || !GanttChartId.TryParse(ToText(row[0]), out GanttChartId? existingChart)
                    || existingChart is null
                    || existingChart.IsDefault)
                {
                    return ConfigWriteOutcome.Refused(ConfigWriteRefusalReason.CataloguePreservationInvalid);
                }

                rows.Add((existingChart.Value, ToText(row[1]), ToText(row[2])));
            }
        }

        string chartValue = chartId.Value;
        // Two write shapes, both scoped to this chart. A NON-EMPTY map updates only the keys it
        // names: a plot-date edit must not drop the size overrides beside it, and it must not
        // shorten the table (ADR-0078 D7 — the row set is the union of what the user changed).
        // An EMPTY map is the "this chart has no overrides" write the orphan pruner and the
        // duplicate preparation use, so it removes every row the chart owns.
        bool removesEveryRow = settings.Count == 0;
        _ = rows.RemoveAll(row =>
            string.Equals(row.ChartId, chartValue, StringComparison.Ordinal)
            && (removesEveryRow || settings.ContainsKey(row.Key)));
        foreach (KeyValuePair<string, string?> entry in settings)
        {
            if (entry.Value is not null)
            {
                rows.Add((chartValue, entry.Key, entry.Value));
            }
        }

        // Deterministic order: chart, then key. The reader does not depend on it, but a
        // rewrite that reorders rows would make every diff of a reopened workbook noisy.
        rows.Sort(static (left, right) =>
        {
            int byChart = string.CompareOrdinal(left.ChartId, right.ChartId);
            return byChart != 0 ? byChart : string.CompareOrdinal(left.Key, right.Key);
        });

        List<object?[]> chartRows = [.. rows.Select(row => new object?[] { row.ChartId, row.Key, row.Value })];
        TableSnapshot snapshot = priorTable is null
            ? new TableSnapshot(
                GanttCatalogues.ChartSettingsAnchor,
                GanttCatalogues.ChartSettingsTableName,
                false,
                [],
                [])
            : new TableSnapshot(
                GanttCatalogues.ChartSettingsAnchor,
                GanttCatalogues.ChartSettingsTableName,
                true,
                [.. ReadHeaders(priorTable)],
                ReadBodyRows(priorTable));
        List<TableSnapshot> snapshots = [snapshot];
        Dictionary<string, Excel.Range> written = new(StringComparer.Ordinal);

        bool original = _application!.DisplayAlerts;
        try
        {
            _application.DisplayAlerts = false;
            if (!TryRewriteTableInPlace(
                    priorTable,
                    GanttCatalogues.ChartSettingsAnchor,
                    GanttCatalogues.ChartSettingsHeaders,
                    chartRows,
                    formatValueColumnAsText: true,
                    growInPlace: true))
            {
                _ = WriteOrReplaceTable(
                    config,
                    GanttCatalogues.ChartSettingsAnchor,
                    GanttCatalogues.ChartSettingsTableName,
                    GanttCatalogues.ChartSettingsHeaders,
                    chartRows,
                    written);
            }
        }
#pragma warning disable CA1031
        catch (Exception)
#pragma warning restore CA1031
        {
            RollBack(config, snapshots, written);
            return ConfigWriteOutcome.Refused(ConfigWriteRefusalReason.HostRejected);
        }
        finally
        {
            _application.DisplayAlerts = original;
        }

        return ConfigWriteOutcome.Ok();
    }

    /// <inheritdoc />
    public ConfigWriteOutcome UpgradeAdditiveSchema()
    {
        Application? application = _application;
        if (application is null)
        {
            return ConfigWriteOutcome.Refused(ConfigWriteRefusalReason.NoActiveWorkbook);
        }

        Workbook? workbook = application.ActiveWorkbook;
        if (workbook is null)
        {
            return ConfigWriteOutcome.Refused(ConfigWriteRefusalReason.NoActiveWorkbook);
        }

        Sheets sheets = workbook.Sheets;
        Worksheet? config = FindConfigSheet(sheets);
        if (config is null)
        {
            return ConfigWriteOutcome.Refused(ConfigWriteRefusalReason.ConfigSheetMissing);
        }

        ProtectionGuardOutcome protection = _protectionGuard.QueryTarget(config);
        if (protection != ProtectionGuardOutcome.NotProtected)
        {
            return ConfigWriteOutcome.Refused(
                protection == ProtectionGuardOutcome.NoActiveWorkbook
                    ? ConfigWriteRefusalReason.NoActiveWorkbook
                    : ConfigWriteRefusalReason.TargetProtected);
        }

        // Read-only phase: the existing settings are the values the append must
        // preserve, and the workbook ID is what keeps the repaired file the same
        // file. Only these two tables are read or written.
        if (!TryReadKeyValues(config, GanttCatalogues.SettingsTableName, out Dictionary<string, string> settings)
            || !TryReadKeyValues(config, GanttCatalogues.ConfigTableName, out Dictionary<string, string> configValues))
        {
            return ConfigWriteOutcome.Refused(ConfigWriteRefusalReason.CataloguePreservationInvalid);
        }

        string? workbookId = configValues.GetValueOrDefault(GanttCatalogues.ConfigWorkbookIdKey);

        // Idempotent: a workbook already at the current version writes nothing. The
        // caller plans this repair only for an older version, but a re-run must not
        // rewrite two tables to say what they already say - and it must not report
        // itself as a repair, so the outcome says it changed nothing.
        if (int.TryParse(
                configValues.GetValueOrDefault(GanttCatalogues.ConfigSchemaVersionKey),
                NumberStyles.Integer,
                CultureInfo.InvariantCulture,
                out int storedVersion)
            && storedVersion >= GanttSchemaVersion.CurrentSchemaVersion)
        {
            return ConfigWriteOutcome.OkWithoutChanges();
        }

        List<TableSnapshot> snapshots = CaptureTables(
            config,
            GanttCatalogues.SettingsTableName,
            GanttCatalogues.ConfigTableName);
        Dictionary<string, Excel.Range> written = new(StringComparer.Ordinal);
        bool original = _application!.DisplayAlerts;
        try
        {
            _application.DisplayAlerts = false;
            _ = WriteOrReplaceTable(
                config,
                GanttCatalogues.SettingsAnchor,
                GanttCatalogues.SettingsTableName,
                GanttCatalogues.SettingsHeaders,
                BuildSettingRows(settings),
                written);

            // Version and hash last and together: a workbook is never stamped 29
            // while its settings table is missing the rows that version expects.
            _ = WriteOrReplaceTable(
                config,
                GanttCatalogues.ConfigAnchor,
                GanttCatalogues.ConfigTableName,
                GanttCatalogues.ConfigHeaders,
                BuildConfigRows(workbookId),
                written);
        }
#pragma warning disable CA1031
        catch (Exception)
#pragma warning restore CA1031
        {
            RollBack(config, snapshots, written);
            return ConfigWriteOutcome.Refused(ConfigWriteRefusalReason.HostRejected);
        }
        finally
        {
            _application.DisplayAlerts = original;
        }

        return ConfigWriteOutcome.Ok();
    }


    /// <summary>
    /// Formats a list column's body as Text so free-text values survive
    /// Excel's locale coercion. Test seam over the COM
    /// <c>Range.NumberFormat</c> assignment.
    /// </summary>
    /// <param name="column">The column to format.</param>
    internal virtual void ApplyTextFormat(ListColumn column)
    {
        Excel.Range? bodyRange = column.DataBodyRange;
        if (bodyRange is { } br)
        {
            br.NumberFormat = "@";
        }
    }

    /// <summary>
    /// Finds a table by exact name on the configuration worksheet.
    /// </summary>
    /// <param name="config">The configuration worksheet.</param>
    /// <param name="tableName">The contract table name.</param>
    /// <returns>The table, or <see langword="null"/>.</returns>
    private ListObject? FindTable(Worksheet config, string tableName)
    {
        ListObjects listObjects = GetListObjects(config);
        int count = listObjects.Count;
        for (int index = 1; index <= count; index++)
        {
            ListObject table = GetTableAt(listObjects, index);
            if (string.Equals(table.Name, tableName, StringComparison.OrdinalIgnoreCase))
            {
                return table;
            }
        }

        return null;
    }

    /// <summary>
    /// Returns the sheet at the one-based index. Test seam over the COM
    /// parameterised <c>Sheets.Item</c> property.
    /// </summary>
    /// <param name="sheets">The workbook's sheets.</param>
    /// <param name="index">The one-based sheet index.</param>
    /// <returns>The sheet at the index.</returns>
    internal virtual object GetSheetAt(Sheets sheets, int index) => sheets[index];

    /// <summary>
    /// Returns a worksheet's list objects. Test seam over the COM property.
    /// </summary>
    /// <param name="worksheet">The configuration worksheet.</param>
    /// <returns>The list objects.</returns>
    internal virtual ListObjects GetListObjects(Worksheet worksheet) => worksheet.ListObjects;

    /// <summary>
    /// Returns the list object at the one-based index. Test seam over the
    /// COM parameterised <c>ListObjects.Item</c> property.
    /// </summary>
    /// <param name="listObjects">The worksheet's list objects.</param>
    /// <param name="index">The one-based table index.</param>
    /// <returns>The list object at the index.</returns>
    internal virtual ListObject GetTableAt(ListObjects listObjects, int index) => listObjects[index];

    /// <summary>
    /// Returns the list column at the one-based index. Test seam over the COM
    /// parameterised <c>ListColumns.Item</c> property, used by the pre-write
    /// header capture.
    /// </summary>
    /// <param name="columns">The table's list columns.</param>
    /// <param name="index">The one-based column index.</param>
    /// <returns>The list column at the index.</returns>
    internal virtual ListColumn GetColumnAt(ListColumns columns, int index) => columns[index];

    /// <summary>
    /// Clears a range's contents without touching its formatting. Test seam
    /// over the COM <c>Range.ClearContents</c> method, used by the rollback to
    /// remove the cells a deleted table left behind.
    /// </summary>
    /// <param name="range">The range to clear.</param>
    internal virtual void ClearContents(Excel.Range range) => range.ClearContents();

    /// <summary>
    /// Adds a table over the source range with header-name behaviour. Test
    /// seam over the COM <c>ListObjects.Add</c> method.
    /// </summary>
    /// <param name="listObjects">The worksheet's list objects.</param>
    /// <param name="source">The extent range (header row plus data rows).</param>
    /// <returns>The created list object.</returns>
    internal virtual ListObject AddTable(ListObjects listObjects, object source) =>
        listObjects.Add(
            XlListObjectSourceType.xlSrcRange,
            source,
            Type.Missing,
            XlYesNoGuess.xlYes,
            Type.Missing);

    /// <summary>
    /// Returns the cell at the one-based row and column. Test seam over the
    /// COM parameterised <c>Range.Item</c> property.
    /// </summary>
    /// <param name="worksheet">The configuration worksheet.</param>
    /// <param name="row">The one-based row.</param>
    /// <param name="column">The one-based column.</param>
    /// <returns>The cell range.</returns>
    internal virtual Excel.Range GetCellRange(Worksheet worksheet, int row, int column) =>
        worksheet.Cells[row, column];

    /// <summary>
    /// Resizes a range. Test seam over the COM parameterised
    /// <c>Range.Resize</c> property.
    /// </summary>
    /// <param name="range">The anchor range.</param>
    /// <param name="rows">The row count.</param>
    /// <param name="columns">The column count.</param>
    /// <returns>The resized range.</returns>
    internal virtual Excel.Range GetResizedRange(Excel.Range range, int rows, int columns) =>
        range.Resize[rows, columns];

    /// <summary>
    /// Formats one column of a range as text. Test seam over the COM
    /// <c>Range.NumberFormat</c> property.
    /// </summary>
    /// <param name="range">The range containing the column.</param>
    /// <param name="columnIndex">The zero-based column index within <paramref name="range"/> to format.</param>
    internal virtual void FormatColumnAsText(Excel.Range range, int columnIndex) =>
        range.Columns[columnIndex + 1].NumberFormat = "@";

    /// <summary>
    /// Returns a table's body range. Test seam over the COM property.
    /// </summary>
    /// <param name="table">The table.</param>
    /// <returns>The body range, or <see langword="null"/> when empty.</returns>
    internal virtual Excel.Range? GetTableBody(ListObject table) => table.DataBodyRange;

    /// <summary>
    /// Returns a table's whole extent (header row plus body). Test seam over the
    /// COM <c>ListObject.Range</c> property, read by the growth resize.
    /// </summary>
    /// <param name="table">The table.</param>
    /// <returns>The extent range, or <see langword="null"/> when the host reports none.</returns>
    internal virtual Excel.Range? GetTableRange(ListObject table) => table.Range;

    /// <summary>
    /// Resizes a table over a new extent without deleting it. Test seam over the
    /// COM <c>ListObject.Resize</c> member, so the growth path can be exercised
    /// without a host.
    /// </summary>
    /// <param name="table">The table.</param>
    /// <param name="range">The extent the table should cover.</param>
    internal virtual void ResizeTable(ListObject table, Excel.Range range) => table.Resize(range);

    /// <summary>
    /// Returns the bulk <c>Value2</c> payload of a range. Test seam so
    /// contract tests inject <c>object[,]</c> without COM.
    /// </summary>
    /// <param name="body">The range.</param>
    /// <returns>The <c>Value2</c> payload.</returns>
    internal virtual object? GetBodyValues(Excel.Range body) => body.Value2;

    /// <summary>
    /// Writes a table's body as one <c>Value2</c> assignment. Test seam over the
    /// COM property, so the in-place settings path can be exercised, and made to
    /// fail after applying the write, without COM. The rectangular payload is
    /// built here, at the interop boundary, so the seam carries rows rather than
    /// a multidimensional array.
    /// </summary>
    /// <param name="body">The data body range.</param>
    /// <param name="rows">The body rows, in contract column order.</param>
    internal virtual void SetBodyValues(Excel.Range body, IReadOnlyList<object?[]> rows)
    {
        int columnCount = rows.Count > 0 ? rows[0].Length : 0;
        // CA1814: Excel's Range.Value2 accepts only a rectangular object
        // array (a COM SAFEARRAY of VARIANT); the multidimensional form is
        // the requirement, not a style choice.
#pragma warning disable CA1814
        object[,] matrix = new object[rows.Count, columnCount];
#pragma warning restore CA1814
        for (int row = 0; row < rows.Count; row++)
        {
            for (int column = 0; column < columnCount; column++)
            {
                matrix[row, column] = rows[row][column] ?? string.Empty;
            }
        }

        body.Value2 = matrix;
    }

    /// <summary>
    /// Returns a table's top-left origin, one-based. Test seam over the COM
    /// <c>ListObject.Range</c> and <c>Range.Row</c>/<c>Range.Column</c> reads;
    /// the range proxy is held in a local.
    /// </summary>
    /// <param name="table">The table.</param>
    /// <returns>The one-based row and column.</returns>
    internal virtual (int Row, int Column) GetTableOrigin(ListObject table)
    {
        Excel.Range range = table.Range;
        return (range.Row, range.Column);
    }

}
