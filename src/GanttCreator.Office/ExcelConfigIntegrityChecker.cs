using GanttCreator.Core;
using GanttCreator.Core.ConfigIntegrity;
using Excel = Microsoft.Office.Interop.Excel;

namespace GanttCreator.Office;

/// <summary>Read-only Excel implementation of <see cref="IConfigIntegrityChecker"/>.</summary>
public class ExcelConfigIntegrityChecker(
    object? application,
    IConfigCatalogueReader? catalogueReader = null,
    IGanttTableReader? tableReader = null,
    IGanttChartLocator? chartLocator = null,
    GanttChartRef? chart = null
) : IConfigIntegrityChecker, ITableWalkSeams
{
    private readonly Excel.Application? _application = application as Excel.Application;
    private readonly IConfigCatalogueReader _catalogueReader = catalogueReader ?? new ExcelConfigCatalogueReader(application);
    private readonly IGanttTableReader _tableReader = tableReader ?? new ExcelGanttTableReader(application);
    private readonly IGanttChartLocator _chartLocator = chartLocator ?? new ExcelGanttChartLocator(application);

    /// <summary>
    /// The chart whose table this check describes, or <see langword="null"/> for the first match.
    /// </summary>
    /// <remarks>
    /// Fix runs from a chart sheet and reports that chart's table findings; describing another
    /// chart's table would offer a repair for a sheet the user is not looking at (owner report
    /// 2026-11-30). The configuration catalogues remain workbook-wide by design.
    /// </remarks>
    private readonly GanttChartRef? _chart = chart;

    /// <inheritdoc />
    public ConfigIntegrityCheckOutcome Check()
    {
        Excel.Application? application = _application;
        Excel.Workbook? workbook = application?.ActiveWorkbook;
        if (application is null || workbook is null)
        {
            return ConfigIntegrityCheckOutcome.NoActiveWorkbook();
        }

        List<ConfigIntegrityFinding> findings = [];
        List<ShapeOwnershipObservation> shapeObservations = [];
        Excel.Sheets sheets = workbook.Sheets;
        Excel.Worksheet? config = FindConfigSheet(sheets);
        if (config is null)
        {
            return ConfigIntegrityCheckOutcome.Ok([
                new ConfigIntegrityFinding(ConfigIntegrityFindingKind.ConfigSheetMissing, "Configuration worksheet is missing."),
            ]);
        }

        if (config.Visible != Excel.XlSheetVisibility.xlSheetVeryHidden)
        {
            findings.Add(
                new ConfigIntegrityFinding(ConfigIntegrityFindingKind.WrongVisibility, "Configuration worksheet is not VeryHidden.")
            );
        }

        int worksheetCount = sheets.Count;
        for (int index = 1; index <= worksheetCount; index++)
        {
            if (
                GetSheetAt(sheets, index) is Excel.Worksheet sheet
                && GanttWorkbookContract.IsConfigSheetName(sheet.Name)
                && !ReferenceEquals(sheet, config)
            )
            {
                findings.Add(
                    new ConfigIntegrityFinding(
                        ConfigIntegrityFindingKind.SecondHelperSheet,
                        "More than one configuration worksheet exists."
                    )
                );
            }
        }

        // Schedule data on the configuration worksheet is refused, never repaired
        // (ADR-0011): the five catalogue tables are all that sheet may carry, so any
        // other table there is either a copied schedule or the user's own data
        // standing where the add-in expects a catalogue. Detected by TABLE rather
        // than by cell, because a stray cell is a note and a table is data — and
        // because a cell-level rule would report every scratch pad as damage.
        foreach (string foreignTable in FindForeignConfigTables(config))
        {
            findings.Add(
                new ConfigIntegrityFinding(
                    ConfigIntegrityFindingKind.ScheduleDataOnConfig,
                    $"The configuration worksheet carries a table named '{foreignTable}', which is not one of the five add-in catalogue tables. Move that data to a visible worksheet and remove the table; this state is reported and never repaired automatically.",
                    TableName: foreignTable
                )
            );
        }

        bool ganttFound =
            TryFindGanttTable(sheets, out Excel.Worksheet? gantt, out Excel.ListObject? ganttTable)
            && gantt is not null
            && ganttTable is not null;
        if (ganttFound)
        {
            // A chart is identified by the chart the caller named, by a sheet-scoped chart
            // identity, or by the default label on the table the contract reserves for the
            // default chart. An un-identified first chart is the default chart and carries no
            // ChartId by design (ADR-0078 D2), so its label must stay admissible. The label
            // alone is never enough: a duplicate's table is tblGanttData_N, so a labelled sheet
            // holding a copied table may be a stray, and admitting it would run the anchor check
            // and let a repair write a sheet-scoped name on a sheet no chart owns (plan §15.2 R1).
            bool onChartSheet = _chart is not null
                || SheetCarriesChartIdentity(gantt!)
                || (GanttWorkbookContract.IsGanttSheetLabel(gantt!.Name)
                    && GanttChartContract.IsDefaultChartTable(ganttTable!.Name));
            bool onConfigurationSheet = ReferenceEquals(gantt, config);
            if (!onChartSheet && !onConfigurationSheet)
            {
                findings.Add(
                    new ConfigIntegrityFinding(
                        ConfigIntegrityFindingKind.DataTableOnUnexpectedSheet,
                        $"The data table '{ganttTable!.Name}' sits on worksheet '{gantt!.Name}', which is not a chart sheet (no standard label and no chart identity). Move the table to a chart sheet; this state is reported and never repaired automatically.",
                        TableName: ganttTable.Name
                    )
                );
            }

            // Extra user columns beside the schema do not stop a render, but the
            // plot anchor, the title column and the export width are all derived
            // from the schema width, so a column the schema never defined silently
            // moves the chart. Reported and never deleted: the column is the
            // analyst's data, and removing it is their decision.
            List<string> unexpectedColumns = FindUnexpectedColumns(ganttTable!);
            if (unexpectedColumns.Count > 0)
            {
                findings.Add(
                    new ConfigIntegrityFinding(
                        ConfigIntegrityFindingKind.ExtraTableColumns,
                        $"The data table carries {unexpectedColumns.Count} column(s) the schema does not define: {string.Join(", ", unexpectedColumns)}. Remove or rename them; the add-in never deletes a column.",
                        TableName: ganttTable!.Name
                    )
                );
            }

            // A table that starts anywhere but the contract origin still renders,
            // because the reader follows it by name, but the title row, the period
            // band and the plot anchor are all stated against fixed rows and columns.
            // Reported and never moved: moving the table is a schema decision.
            Excel.Range tableRange = ganttTable!.Range;
            int headerRow = tableRange.Row;
            int firstColumn = tableRange.Column;
            if (!GanttSheetLayout.IsAtContractOrigin(headerRow, firstColumn))
            {
                findings.Add(
                    new ConfigIntegrityFinding(
                        ConfigIntegrityFindingKind.TableOffContractOrigin,
                        $"The data table starts at row {headerRow}, column {firstColumn}; the chart layout expects row {GanttSheetLayout.HeaderRowIndex}, column {GanttSheetLayout.TableOriginColumnIndex}. Rows inserted above the table, or a table moved sideways, shift the chart against its title and period band; this is reported and never moved automatically.",
                        TableName: ganttTable.Name
                    )
                );
            }

            // A sheet-scoped anchor means something only on the worksheet that is
            // meant to carry the chart. Checking it elsewhere reports a missing
            // anchor as if the chart were merely stale, and the anchor repair
            // writes to whichever sheet holds the table — a name on a sheet no
            // repair path owns. The same gate now admits a duplicated chart, whose
            // anchor and owned shapes were previously never examined at all.
            if (onChartSheet)
            {
                string expectedAnchor = GanttSheetLayout.BuildPlotAnchorRefersTo(gantt!.Name);
                Excel.Names sheetNames = gantt.Names;
                Excel.Name? anchor = FindName(sheetNames, GanttWorkbookContract.PlotAnchorDefinedName);
                if (anchor is null || !string.Equals(anchor.RefersTo, expectedAnchor, StringComparison.Ordinal))
                {
                    findings.Add(
                        new ConfigIntegrityFinding(
                            ConfigIntegrityFindingKind.PlotAnchorDisagreement,
                            "The stored plot anchor does not match the live Gantt table."
                        )
                    );
                }

                // A shape whose name is one this writer creates, but whose ownership
                // tag is absent or no longer matches that name, is the orphaned half
                // of the ownership contract: ListOwned cannot see it, so no refresh
                // reconciles or deletes it and every reconciliation scan treats it as
                // unowned. Reported and never deleted — a shape without a matching tag
                // cannot be proved owned, so deleting it because its name looks like
                // ours would breach the unowned-content invariant. The repair matrix
                // for ownership damage is R9.4's, and it consumes this finding rather
                // than re-detecting the same state: the finding now carries the exact
                // shape name and collection index so the command can exclude only a
                // strictly proven copy. The index is the identity: the host preserves
                // a custom name through copy/paste, so a same-name damaged shape at a
                // different index must keep its finding.
                //
                // One scan produces both the damaged shapes and the observations the
                // duplicate classifier consumes, so the two can never disagree about
                // which shapes the host holds or in what order.
                List<(string Name, int CollectionIndex)> damagedShapes = [];
                ScanShapes(gantt, damagedShapes, shapeObservations);
                foreach ((string orphanedShape, int collectionIndex) in damagedShapes)
                {
                    findings.Add(
                        new ConfigIntegrityFinding(
                            ConfigIntegrityFindingKind.OwnedShapeWithoutValidTag,
                            $"The shape named '{orphanedShape}' on worksheet '{gantt.Name}' is named like one the add-in creates, but its ownership tag is missing or does not match that name. A shape without a matching tag cannot be proved owned, so the add-in never deletes it; this state is reported and never repaired automatically.",
                            ShapeName: orphanedShape,
                            ShapeCollectionIndex: collectionIndex
                        )
                    );
                }
            }

            Excel.Names workbookNames = workbook.Names;
            if (FindName(workbookNames, GanttWorkbookContract.TypeOptionsDefinedName) is null)
            {
                findings.Add(
                    new ConfigIntegrityFinding(ConfigIntegrityFindingKind.TypeOptionsMissing, "The TypeOptions defined name is missing.")
                );
            }
        }

        ConfigReadOutcome catalogue = _catalogueReader.Read();
        if (!catalogue.Succeeded)
        {
            AddCatalogueFinding(findings, catalogue.Refusal!.Value, catalogue.RefusedTable);
        }
        else
        {
            AddOrphanChartSettingsFindings(findings, catalogue);
        }

        AddAmbiguousChartIdentityFindings(findings);

        // One entry point: the chart is the argument (plan §15 C1). The checker inspects one chart when
        // it was given one, and otherwise the workbook's first chart — the default chart's table — which
        // is what the deleted first-match read found. Naming it is the point: the plain branch was the
        // silent wrong target plan §16.12 C1c removed.
        GanttTableReadOutcome rows = _tableReader.Read(_chart ?? GanttChartContract.DefaultChart);
        if (rows.Succeeded)
        {
            GanttValidationOutcome validation = GanttRowValidator.Validate(rows.Rows);
            foreach (GanttValidationIssue issue in validation.Issues.Where(issue =>
                    issue.Code is GanttValidationCodes.IdMissingOrMalformed or GanttValidationCodes.DuplicateId
                )
            )
            {
                findings.Add(
                    new ConfigIntegrityFinding(
                        ConfigIntegrityFindingKind.IdentityDamage,
                        $"Row identity requires repair at row {issue.RowNumber}.",
                        RowNumber: issue.RowNumber
                    )
                );
            }
        }

        return ConfigIntegrityCheckOutcome.Ok(
            [.. ConfigIntegrityPlan.Build(findings).Findings],
            shapeObservations);
    }

    private void AddCatalogueFinding(
        List<ConfigIntegrityFinding> findings,
        ConfigReadRefusalReason refusal,
        string? refusedTable)
    {
        // ADR-0073: a schema bump surfaces as a row-count or hash refusal. Ask
        // the reader for the stored version and settings keys, and only then
        // decide whether the change is a provable settings-only append. Anything
        // else keeps the existing structural mapping below.
        if (refusal is ConfigReadRefusalReason.RowCountMismatch or ConfigReadRefusalReason.CatalogueHashMismatch)
        {
            ConfigSchemaObservation? observation = _catalogueReader.ObserveSchema();
            if (observation is not null)
            {
                if (observation.StoredVersion > GanttSchemaVersion.CurrentSchemaVersion)
                {
                    findings.Add(new ConfigIntegrityFinding(
                        ConfigIntegrityFindingKind.SchemaVersionNewer,
                        $"The workbook schema is version {observation.StoredVersion}; this add-in requires {GanttSchemaVersion.CurrentSchemaVersion}."));
                    return;
                }

                if (observation.StoredVersion < GanttSchemaVersion.CurrentSchemaVersion)
                {
                    AdditiveSchemaUpgradeOutcome upgrade = AdditiveSchemaUpgrade.TryPlan(
                        observation.StoredVersion,
                        observation.SettingsKeys,
                        GanttSchemaVersion.CurrentSchemaVersion,
                        [.. GanttCatalogues.Settings.Select(setting => setting.Key)]);
                    findings.Add(
                        upgrade.Succeeded
                            ? new ConfigIntegrityFinding(
                                ConfigIntegrityFindingKind.SchemaVersionOlderAdditive,
                                upgrade.Plan!.MissingKeys.Count == 0
                                    ? $"Schema version {observation.StoredVersion} can be upgraded in place: no settings rows are missing, so the change is a table-only schema change."
                                    : $"Schema version {observation.StoredVersion} can be upgraded in place by adding {upgrade.Plan.MissingKeys.Count} settings row(s).")
                            : new ConfigIntegrityFinding(
                                ConfigIntegrityFindingKind.SchemaVersionOlder,
                                $"Schema version {observation.StoredVersion} needs the confirmation-required repair: {upgrade.Refusal}."));
                    return;
                }
            }
        }

        ConfigIntegrityFindingKind kind = refusal switch
        {
            ConfigReadRefusalReason.NoActiveWorkbook => ConfigIntegrityFindingKind.Unknown,
            ConfigReadRefusalReason.ConfigSheetMissing => ConfigIntegrityFindingKind.ConfigSheetMissing,
            ConfigReadRefusalReason.CatalogueHashMismatch => ConfigIntegrityFindingKind.CatalogueHashMismatch,
            ConfigReadRefusalReason.TableMissing => ConfigIntegrityFindingKind.CatalogueTableMissing,
            ConfigReadRefusalReason.HeaderMismatch => ConfigIntegrityFindingKind.CatalogueTableCorrupt,
            ConfigReadRefusalReason.RowCountMismatch => ConfigIntegrityFindingKind.CatalogueTableCorrupt,
            ConfigReadRefusalReason.CatalogueMismatch => ConfigIntegrityFindingKind.CatalogueTableCorrupt,
            ConfigReadRefusalReason.ValueOutOfRange => ConfigIntegrityFindingKind.CatalogueTableCorrupt,
            ConfigReadRefusalReason.BadColourFormat => ConfigIntegrityFindingKind.CatalogueTableCorrupt,
            _ => ConfigIntegrityFindingKind.Unknown,
        };
        findings.Add(new ConfigIntegrityFinding(
            kind,
            $"Catalogue reader refused: {refusal}.",
            TableName: refusedTable));
    }

    /// <summary>
    /// Reports worksheets that kept another chart's identity (ADR-0078 D9).
    /// </summary>
    /// <param name="findings">The finding list to append to.</param>
    private void AddAmbiguousChartIdentityFindings(List<ConfigIntegrityFinding> findings)
    {
        IReadOnlyList<GanttChartAmbiguousCopy> copies;
        try
        {
            copies = _chartLocator.FindAmbiguousCopies();
        }
        catch (System.Runtime.InteropServices.COMException)
        {
            return;
        }

        foreach (GanttChartAmbiguousCopy copy in copies)
        {
            findings.Add(
                new ConfigIntegrityFinding(
                    ConfigIntegrityFindingKind.ChartIdAmbiguous,
                    $"Worksheet '{copy.SheetName}' carries the same chart identity as another sheet (a native Move or Copy). Fix gives it a fresh identity and the next free table name; every row is preserved.",
                    TableName: copy.TableName
                )
            );
        }
    }

    /// <summary>
    /// Reports per-chart settings rows whose chart no worksheet carries (ADR-0078 D11).
    /// </summary>
    /// <param name="findings">The finding list to append to.</param>
    /// <param name="catalogue">The successful configuration read that carried the overrides.</param>
    /// <remarks>
    /// <para>
    /// Report-only. Pruning the rows is the confirmation half of D11 and belongs to Fix; deleting
    /// settings for a chart the user is about to restore would silently lose their overrides.
    /// </para>
    /// <para>
    /// One finding per orphan id, ordered by the id text so the plan is deterministic. A locator
    /// failure yields no findings rather than a false orphan claim: the charts are unknown, not
    /// absent.
    /// </para>
    /// </remarks>
    private void AddOrphanChartSettingsFindings(List<ConfigIntegrityFinding> findings, ConfigReadOutcome catalogue)
    {
        if (catalogue.ChartSettings.Count == 0)
        {
            return;
        }

        HashSet<GanttChartId> known;
        try
        {
            known = [.. _chartLocator.FindAllCharts().Select(chart => chart.Id)];
        }
        catch (System.Runtime.InteropServices.COMException)
        {
            // The enumeration refused, so absence is unproven; saying a chart is gone would be a
            // false accusation against a workbook the add-in could not read.
            return;
        }

        foreach (GanttChartId orphan in catalogue.ChartSettings.Keys
                     .Where(id => !known.Contains(id))
                     .OrderBy(id => id.Value, StringComparer.Ordinal))
        {
            findings.Add(
                new ConfigIntegrityFinding(
                    ConfigIntegrityFindingKind.OrphanChartSettings,
                    $"Chart settings exist for chart id '{orphan.Value}', but no worksheet in this workbook carries that id. The rows are kept until you confirm their removal with Fix."
                )
            );
        }
    }

    private bool TryFindGanttTable(Excel.Sheets sheets, out Excel.Worksheet? worksheet, out Excel.ListObject? table) =>
        GanttChartTableWalk.TryLocate(
            sheets,
            _chart,
            this,
            GanttChartContract.IsDataTableName,
            out worksheet,
            out table);

    // ---- ITableWalkSeams (explicit: the seams stay internal to this checker) ----

    int ITableWalkSeams.GetSheetCount(Excel.Sheets sheets) => sheets.Count;

    object? ITableWalkSeams.GetSheetAt(Excel.Sheets sheets, int index) => GetSheetAt(sheets, index);

    int ITableWalkSeams.GetListObjectCount(Excel.ListObjects objects) => objects.Count;

    Excel.ListObject? ITableWalkSeams.GetTableAt(Excel.ListObjects objects, int index) => objects[index];

    void ITableWalkSeams.ReleaseAcquired(object? proxy) => ComProxyRelease.Release(proxy);

    private static Excel.Name? FindName(Excel.Names names, string nameText)
    {
        int count = names.Count;
        for (int index = 1; index <= count; index++)
        {
            Excel.Name candidate = names.Item(index);
            if (GanttWorkbookContract.IsScopedName(candidate.Name, nameText))
            {
                return candidate;
            }
        }

        return null;
    }

    /// <summary>
    /// Whether a worksheet carries the sheet-scoped chart identity that makes it a chart.
    /// </summary>
    /// <param name="worksheet">The candidate worksheet.</param>
    /// <returns><see langword="true"/> when a <c>GanttCreator.ChartId</c> name parses on it.</returns>
    /// <remarks>
    /// The rule lives in <see cref="ChartIdentityReader"/> so no caller can read a different
    /// identity from the same sheet (plan §15.2 R2). This method keeps its seam so a contract test
    /// can override the answer, and keeps the collection's release here: the sheet's name
    /// collection is this checker's proxy, not the reader's.
    /// </remarks>
    internal virtual bool SheetCarriesChartIdentity(Excel.Worksheet worksheet)
    {
        Excel.Names names = worksheet.Names;
        try
        {
            return ChartIdentityReader.HasIdentity(
                names,
                static collection => collection.Count,
                static (collection, index) => collection.Item(index),
                ComProxyRelease.Release);
        }
        finally
        {
            ComProxyRelease.Release(names);
        }
    }


    private Excel.Worksheet? FindConfigSheet(Excel.Sheets sheets)
    {
        int count = sheets.Count;
        for (int index = 1; index <= count; index++)
        {
            if (
                GetSheetAt(sheets, index) is Excel.Worksheet worksheet
                && GanttWorkbookContract.IsConfigSheetName(worksheet.Name)
            )
            {
                return worksheet;
            }
        }

        return null;
    }

    internal virtual Excel.Worksheet GetSheetAt(Excel.Sheets sheets, int index) => sheets[index];

    /// <summary>
    /// Names of the live table columns the schema does not define.
    /// </summary>
    /// <remarks>
    /// Answered only when every required schema column is present. A renamed or
    /// deleted column is structure damage with its own repair owner, and calling
    /// the rename an extra column would report one injury twice. The comparison
    /// is ordinal because the table reader resolves headers that way; any other
    /// rule would call a case-shifted header "extra" while the reader calls it
    /// missing.
    /// </remarks>
    /// <param name="table">The Gantt data table.</param>
    /// <returns>The unexpected column names in table order, or an empty list.</returns>
    private static List<string> FindUnexpectedColumns(Excel.ListObject table)
    {
        List<string> live = [];
        Excel.ListColumns columns = table.ListColumns;
        int count = columns.Count;
        for (int index = 1; index <= count; index++)
        {
            live.Add(columns[index].Name);
        }

        bool schemaComplete = GanttTableSchema
            .Default.Columns.Where(column => column.IsRequired)
            .All(column => live.Contains(column.Name, StringComparer.Ordinal));

        return schemaComplete
            ? [.. live.Where(name => !GanttTableSchema.Default.TryGetColumn(name, out _))]
            : [];
    }

    /// <summary>
    /// Produces the damaged shape names and the duplicate-proof observations from one
    /// pass over the worksheet's shapes.
    /// </summary>
    /// <remarks>
    /// <para>
    /// Two tests decide damage, and both are needed. The name test is
    /// <see cref="ExcelShapeWriter.CouldBeOwnedName"/>, reused rather than restated so
    /// this scan and the ownership scan cannot disagree about which names this writer
    /// can create; it is a name test, not an ownership proof.
    /// </para>
    /// <para>
    /// The tag test reports only evidence of a <em>damaged</em> tag: no alternative
    /// text at all, or text that still carries the ownership prefix but is not the tag
    /// this name would produce (the "renamed" half, including a valid tag for some
    /// other identifier). A shape whose alternative text is a user's own description is
    /// left alone. "Could not be proved owned" is true of every drawing a user ever
    /// made, and a colon in a shape name must not turn one into a finding: this is a
    /// finding that refuses the repair plan, so a false positive is not free.
    /// </para>
    /// <para>
    /// The observation set is wider than the damage set by exactly the contract's own
    /// survivors: every prefix-tagged shape and every shape whose name could be owned
    /// but whose alternative text is blank. A shape with an owned-looking name and a
    /// user description is omitted, because the classifier must never consider it.
    /// </para>
    /// </remarks>
    /// <param name="worksheet">The worksheet that carries the chart.</param>
    /// <param name="damaged">Receives the damaged shapes (name and collection index) in collection order.</param>
    /// <param name="observations">Receives every duplicate-proof observation in collection order.</param>
    private static void ScanShapes(
        Excel.Worksheet worksheet,
        List<(string Name, int CollectionIndex)> damaged,
        List<ShapeOwnershipObservation> observations)
    {
        Excel.Shapes shapes = worksheet.Shapes;
        int count = shapes.Count;
        for (int index = 1; index <= count; index++)
        {
            Excel.Shape shape = shapes.Item(index);
            string name = shape.Name;
            if (string.IsNullOrWhiteSpace(name))
            {
                continue;
            }

            string? alternativeText = shape.AlternativeText;
            bool couldBeOwned = ExcelShapeWriter.CouldBeOwnedName(name);
            bool carriesPrefix = ShapeOwnershipTag.HasOwnershipPrefix(alternativeText);
            bool blankText = string.IsNullOrWhiteSpace(alternativeText);

            if (
                couldBeOwned
                && !string.Equals(
                    alternativeText,
                    ShapeOwnershipTag.ForPrimitiveId(name),
                    StringComparison.Ordinal
                )
                && (blankText || carriesPrefix)
            )
            {
                damaged.Add((name, index));
            }

            if (carriesPrefix || (couldBeOwned && blankText))
            {
                observations.Add(new ShapeOwnershipObservation(name, alternativeText, index));
            }
        }
    }

    /// <summary>
    /// Names of the tables on the configuration worksheet that are not contract
    /// catalogue tables.
    /// </summary>
    /// <param name="config">The configuration worksheet.</param>
    /// <returns>The foreign table names in collection order.</returns>
    private static List<string> FindForeignConfigTables(Excel.Worksheet config)
    {
        List<string> foreign = [];
        Excel.ListObjects tables = config.ListObjects;
        int count = tables.Count;
        for (int index = 1; index <= count; index++)
        {
            Excel.ListObject table = tables[index];
            string name = table.Name;
            // Case-insensitive because Excel treats table names that way, so a
            // catalogue renamed to different case is still the catalogue.
            if (
                !GanttCatalogues.ContractTableNames.Any(contract =>
                    string.Equals(contract, name, StringComparison.OrdinalIgnoreCase)
                )
            )
            {
                foreign.Add(name);
            }
        }

        return foreign;
    }
}
