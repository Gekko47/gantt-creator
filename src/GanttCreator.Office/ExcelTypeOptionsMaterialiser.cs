using System.Runtime.InteropServices;
using GanttCreator.Core;
using Excel = Microsoft.Office.Interop.Excel;

namespace GanttCreator.Office;

/// <summary>Live Excel adapter for the TypeOptions name and Type-column list rule.</summary>
public class ExcelTypeOptionsMaterialiser(
    object? application,
    IConfigCatalogueReader? catalogueReader = null,
    IWorksheetProtectionGuard? protectionGuard = null,
    GanttChartRef? chart = null,
    Action<string>? trace = null,
    IWorksheetProtectionPort? protectionPort = null,
    ProtectionArmingState? armingState = null) : ITypeOptionsMaterialiser
{
    private readonly Excel.Application? _application = application as Excel.Application;

    /// <summary>
    /// Optional diagnostic sink for the individual host operations this adapter performs, or
    /// <see langword="null"/> for no trace.
    /// </summary>
    /// <remarks>
    /// The R5.26 live gate surfaced <c>0x800A03EC</c> from inside this class without naming the
    /// call. The sink exists so the token emitted before each COM operation identifies the one that
    /// raised; it never changes what the adapter does.
    /// </remarks>
    private readonly Action<string>? _trace = trace;

    /// <summary>
    /// The port the release window uses to read, release and re-apply the chart's protection.
    /// </summary>
    /// <remarks>
    /// Live 2026-12-06: <c>Validation.Add</c> is refused with <c>0x800A03EC</c> on a sheet carrying
    /// the add-in's own <c>UserInterfaceOnly</c> protection. The write is therefore routed through
    /// the ADR-0055 release window, exactly like every other structural write.
    /// </remarks>
    private readonly IWorksheetProtectionPort _protectionPort =
        protectionPort ?? new ExcelWorksheetProtectionPort(application);

    /// <summary>
    /// The session arming memory the release window consults, or
    /// <see cref="ProtectionArmingState.Shared"/> for the live composition.
    /// </summary>
    private readonly ProtectionArmingState _armingState = armingState ?? ProtectionArmingState.Shared;

    /// <summary>
    /// The chart whose Type column is validated, or <see langword="null"/> for the workbook's
    /// first chart (ADR-0078 D4). Add Row on a duplicated chart names it, so the validation lands
    /// on that chart's table instead of the first one.
    /// </summary>
    private readonly GanttChartRef? _chart = chart;
    private readonly IConfigCatalogueReader _catalogueReader =
        catalogueReader ?? new ExcelConfigCatalogueReader(application);
    private readonly IWorksheetProtectionGuard _protectionGuard =
        protectionGuard ?? new ExcelWorksheetProtectionGuard(application);

    /// <inheritdoc />
    public TypeOptionsMaterialiseOutcome Materialise()
    {
        // ADR-0008 D4: the shared protection guard is intentionally the first
        // operation in this mutating entry point, before any workbook access.
        ProtectionGuardOutcome activeProtection = _protectionGuard.Query();
        return Apply(activeProtection, allowStaleNameTargetReplacement: false, skipWhenCurrent: false);
    }

    /// <inheritdoc />
    public TypeOptionsMaterialiseOutcome MaterialiseForRepair()
    {
        ProtectionGuardOutcome activeProtection = _protectionGuard.Query();
        return Apply(activeProtection, allowStaleNameTargetReplacement: true, skipWhenCurrent: false);
    }

    /// <summary>
    /// Returns success without writing when the stored TypeOptions name and the
    /// Type-column validation already match what this adapter would write, so a
    /// scaffold row does not re-delete and re-add the same validation on every
    /// Add Row.
    /// </summary>
    /// <remarks>
    /// Currency is only ever a reason to skip work. Anything that is missing,
    /// stale, or unreadable falls through to the ordinary
    /// <see cref="Materialise"/>, including the
    /// <see cref="TypeOptionsRefusalReason.NameTargetInvalid"/> refusal, so this
    /// never repairs a name it did not write.
    /// </remarks>
    /// <returns>The typed ensure result.</returns>
    public TypeOptionsMaterialiseOutcome EnsureCurrent()
    {
        ProtectionGuardOutcome activeProtection = _protectionGuard.Query();
        return Apply(activeProtection, allowStaleNameTargetReplacement: false, skipWhenCurrent: true);
    }

    private TypeOptionsMaterialiseOutcome Apply(
        ProtectionGuardOutcome activeProtection,
        bool allowStaleNameTargetReplacement,
        bool skipWhenCurrent)
    {
        if (activeProtection != ProtectionGuardOutcome.NotProtected)
        {
            return TypeOptionsMaterialiseOutcome.Refused(
                activeProtection == ProtectionGuardOutcome.NoActiveWorkbook
                    ? TypeOptionsRefusalReason.NoActiveWorkbook
                    : TypeOptionsRefusalReason.TargetProtected);
        }

        Excel.Application? application = _application;
        Excel.Workbook? workbook = application?.ActiveWorkbook;
        if (workbook is null)
        {
            return TypeOptionsMaterialiseOutcome.Refused(TypeOptionsRefusalReason.NoActiveWorkbook);
        }

        TraceEntryProtection(workbook);

        ConfigReadOutcome catalogue = _catalogueReader.Read();
        if (!catalogue.Succeeded)
        {
            return TypeOptionsMaterialiseOutcome.Refused(
                catalogue.Refusal == ConfigReadRefusalReason.ConfigSheetMissing
                    ? TypeOptionsRefusalReason.ConfigSheetMissing
                    : catalogue.Refusal == ConfigReadRefusalReason.TableMissing
                        ? TypeOptionsRefusalReason.TableMissing
                        : TypeOptionsRefusalReason.CatalogueHashMismatch);
        }

        _trace?.Invoke("gantt.typeoptions read sheets");
        Excel.Sheets sheets = workbook.Sheets;
        _trace?.Invoke("gantt.typeoptions find config-sheet");
        Excel.Worksheet? config = FindSheet(sheets, GanttWorkbookContract.ConfigSheetName);
        _trace?.Invoke("gantt.typeoptions find gantt-sheet");
        Excel.Worksheet? gantt = _chart is { } chart
            ? FindSheet(sheets, chart.SheetName)
            : FindTableSheet(sheets, GanttTableSchema.TableName);
        if (config is null || gantt is null)
        {
            return TypeOptionsMaterialiseOutcome.Refused(
                config is null
                    ? TypeOptionsRefusalReason.ConfigSheetMissing
                    : TypeOptionsRefusalReason.TableMissing);
        }

        _trace?.Invoke("gantt.typeoptions query target-protection");
        ProtectionGuardOutcome protection = _protectionGuard.QueryTarget(config);
        if (protection != ProtectionGuardOutcome.NotProtected)
        {
            return TypeOptionsMaterialiseOutcome.Refused(
                protection == ProtectionGuardOutcome.NoActiveWorkbook
                    ? TypeOptionsRefusalReason.NoActiveWorkbook
                    : TypeOptionsRefusalReason.TargetProtected);
        }

        _trace?.Invoke("gantt.typeoptions find types-table");
        Excel.ListObject? types = FindTable(config, GanttCatalogues.TypesTableName);
        _trace?.Invoke("gantt.typeoptions find data-table");
        Excel.ListObject? data = FindTable(gantt, _chart?.DataTableName ?? GanttTableSchema.TableName);
        if (types is null || data is null)
        {
            return TypeOptionsMaterialiseOutcome.Refused(TypeOptionsRefusalReason.TableMissing);
        }

        _trace?.Invoke("gantt.typeoptions find type-column");
        Excel.ListColumn? typeColumn = FindColumn(data, "Type");
        _trace?.Invoke("gantt.typeoptions find display-name-column");
        Excel.ListColumn? displayNameColumn = FindColumn(types, "DisplayName");
        if (typeColumn is null || displayNameColumn is null)
        {
            return TypeOptionsMaterialiseOutcome.Refused(TypeOptionsRefusalReason.TableMissing);
        }

        _trace?.Invoke("gantt.typeoptions read options-body");
        Excel.Range? optionsRange = displayNameColumn.DataBodyRange;
        if (optionsRange is null)
        {
            return TypeOptionsMaterialiseOutcome.Refused(TypeOptionsRefusalReason.CatalogueHashMismatch);
        }

        _trace?.Invoke("gantt.typeoptions read names");
        Excel.Names names = workbook.Names;
        _trace?.Invoke("gantt.typeoptions read existing-name");
        Excel.Name? existingName = FindName(names, GanttWorkbookContract.TypeOptionsDefinedName);
        _trace?.Invoke("gantt.typeoptions read name-target");
        string expectedRefersTo = GetRefersTo(config.Name, optionsRange);
        _trace?.Invoke("gantt.typeoptions read stored-name-target");
        bool nameIsCurrent =
            existingName is not null && RefersToMatches(existingName.RefersTo, expectedRefersTo);

        if (existingName is not null && !nameIsCurrent && !allowStaleNameTargetReplacement)
        {
            return TypeOptionsMaterialiseOutcome.Refused(TypeOptionsRefusalReason.NameTargetInvalid);
        }

        _trace?.Invoke("gantt.typeoptions read type-body");
        Excel.Range? typeRange = typeColumn.DataBodyRange;
        if (skipWhenCurrent && nameIsCurrent && ValidationIsCurrent(typeRange))
        {
            return TypeOptionsMaterialiseOutcome.Ok();
        }

        using (IDisposable? releaseWindow = OpenReleaseWindowWhenProtected())
        {
            if (releaseWindow is not null && IsStillProtected())
            {
                // The host kept the sheet protected after the release, so the validation write would
                // be refused. Return the same actionable refusal the guard uses rather than letting
                // a raw host exception escape from the write.
                return TypeOptionsMaterialiseOutcome.Refused(TypeOptionsRefusalReason.TargetProtected);
            }

            SetName(names, GanttWorkbookContract.TypeOptionsDefinedName, expectedRefersTo, _trace);
            if (typeRange is not null)
            {
                ApplyColumnValidation(typeRange);
            }
        }

        return TypeOptionsMaterialiseOutcome.Ok();
    }

    /// <summary>
    /// Opens the ADR-0055 release window only when the host still reports the chart's sheet
    /// protected, and returns the scope that closes it.
    /// </summary>
    /// <returns>The window scope, or <see langword="null"/> when no release is needed.</returns>
    /// <remarks>
    /// A structural command such as Add Row already holds a release window when it reaches this
    /// adapter, so the sheet is observably unprotected here and this makes no host write: the outer
    /// window owns both the release and the re-protect. When nothing has released the sheet — the
    /// reopened-insert path — this window releases before the validation write and re-applies the
    /// add-in's protection on close.
    /// </remarks>
    private IDisposable? OpenReleaseWindowWhenProtected()
    {
        WorksheetProtectionState? observed = _protectionPort.Read(_chart);
        if (observed is not { } state || (!state.ContentsProtected && !state.ShapesProtected))
        {
            return null;
        }

        _trace?.Invoke("gantt.typeoptions release window open");
        return new WorksheetProtectionWindow(_protectionPort, _armingState, _chart, _trace).Open();
    }

    /// <summary>Whether the host still reports the chart's sheet protected after a release.</summary>
    /// <returns><see langword="true"/> when either flag is set or the state cannot be read.</returns>
    private bool IsStillProtected()
    {
        WorksheetProtectionState? observed = _protectionPort.Read(_chart);
        return observed is null || observed.ContentsProtected || observed.ShapesProtected;
    }

    internal virtual void ApplyColumnValidation(Excel.Range typeRange)
    {
        _trace?.Invoke("gantt.typeoptions validation read");
        Excel.Validation validation = typeRange.Validation;
        _trace?.Invoke("gantt.typeoptions validation delete");
        validation.Delete();
        _trace?.Invoke("gantt.typeoptions validation add");
        validation.Add(
            Excel.XlDVType.xlValidateList,
            Excel.XlDVAlertStyle.xlValidAlertStop,
            Type.Missing,
            $"={GanttWorkbookContract.TypeOptionsDefinedName}",
            Type.Missing);
        _trace?.Invoke("gantt.typeoptions validation in-cell-dropdown");
        validation.InCellDropdown = true;
        _trace?.Invoke("gantt.typeoptions validation ignore-blank");
        validation.IgnoreBlank = false;
        _trace?.Invoke("gantt.typeoptions validation show-error");
        validation.ShowError = true;
        _trace?.Invoke("gantt.typeoptions validation applied");
    }

    /// <summary>
    /// Builds the <c>=Sheet!Address</c> target for a catalogue range.
    /// </summary>
    /// <remarks>
    /// Virtual so contract tests can substitute it: <c>Range.Address</c> is a
    /// COM parameterised property, which an expression tree cannot contain
    /// (CS0855), so it cannot be mocked directly.
    /// </remarks>
    /// <param name="sheetName">The configuration worksheet name.</param>
    /// <param name="range">The catalogue range to reference.</param>
    /// <returns>The name target this adapter would write.</returns>
    internal virtual string GetRefersTo(string sheetName, Excel.Range range) =>
        BuildRefersTo(sheetName, range);

    /// <summary>
    /// Returns whether the Type body already carries this adapter's list
    /// validation against the TypeOptions name.
    /// </summary>
    /// <remarks>
    /// A read failure is reported as "not current" so the caller re-applies the
    /// validation rather than assuming a state it could not confirm. The
    /// re-application is idempotent, so the fallback is safe.
    /// </remarks>
    /// <param name="typeRange">The Type column's data body, or null when empty.</param>
    /// <returns><see langword="true"/> only when the stored validation is current.</returns>
    private static bool ValidationIsCurrent(Excel.Range? typeRange)
    {
        if (typeRange is null)
        {
            return false;
        }

        try
        {
            Excel.Validation validation = typeRange.Validation;
            // The PIA surfaces Validation.Type as the raw int; the integration
            // test asserts against the same cast.
            if ((Excel.XlDVType)validation.Type != Excel.XlDVType.xlValidateList)
            {
                return false;
            }

            string formula = validation.Formula1;
            return string.Equals(
                formula?.Trim(),
                $"={GanttWorkbookContract.TypeOptionsDefinedName}",
                StringComparison.OrdinalIgnoreCase);
        }
        catch (COMException)
        {
            return false;
        }
    }

    private static string BuildRefersTo(string sheetName, Excel.Range range)
    {
        string address = range.Address[true, true]
            ?? throw new InvalidOperationException("TypeOptions range has no address.");
        return $"='{sheetName.Replace("'", "''", StringComparison.Ordinal)}'!{address}";
    }

    /// <summary>
    /// Returns whether an existing name designates the same sheet and address this
    /// materialiser would write.
    /// </summary>
    /// <remarks>
    /// <para>
    /// Excel normalises a stored name's <c>RefersTo</c>: it drops the quotes around
    /// a sheet name that does not need them, so a name this adapter wrote as
    /// <c>='_GanttCreatorConfig'!$B$2:$B$17</c> is read back as
    /// <c>=_GanttCreatorConfig!$B$2:$B$17</c>. Comparing the raw strings with
    /// <see cref="StringComparison.Ordinal"/> therefore rejected the adapter's own
    /// correct value on every call and refused every Add Row.
    /// </para>
    /// <para>
    /// The sheet name is compared case-insensitively (Excel treats sheet names that
    /// way) after unquoting and unescaping; the range address is compared Ordinally,
    /// so a name pointing at a different range is still refused.
    /// </para>
    /// </remarks>
    /// <param name="existingRefersTo">The stored name's target as Excel reports it.</param>
    /// <param name="expectedRefersTo">The target this materialiser would write.</param>
    /// <returns>Whether both designate the same sheet and address.</returns>
    internal static bool RefersToMatches(string? existingRefersTo, string expectedRefersTo)
    {
        if (existingRefersTo is null)
        {
            return false;
        }

        NameTarget existing = ParseRefersTo(existingRefersTo);
        NameTarget expected = ParseRefersTo(expectedRefersTo);

        // Both targets must parse; an unparsable one is a mismatch, not a match.
        return existing.IsParsed
            && expected.IsParsed
            && string.Equals(existing.Sheet, expected.Sheet, StringComparison.OrdinalIgnoreCase)
            && string.Equals(existing.Address, expected.Address, StringComparison.Ordinal);
    }

    /// <summary>A <c>=Sheet!Address</c> name target split into its parts.</summary>
    /// <param name="Sheet">The unquoted, unescaped sheet name.</param>
    /// <param name="Address">The range address.</param>
    private readonly record struct NameTarget(string Sheet, string Address)
    {
        /// <summary>Gets whether the target carried both a sheet and an address.</summary>
        public bool IsParsed => Sheet.Length > 0 && Address.Length > 0;
    }

    /// <summary>
    /// Splits a <c>=Sheet!Address</c> name target into its unquoted, unescaped
    /// sheet name and its range address.
    /// </summary>
    /// <param name="refersTo">The name target.</param>
    /// <returns>The parsed parts, both empty when the target cannot be split.</returns>
    private static NameTarget ParseRefersTo(string refersTo)
    {
        string text = refersTo.TrimStart('=').Trim();
        int separator = text.LastIndexOf('!');
        if (separator <= 0 || separator == text.Length - 1)
        {
            return new NameTarget(string.Empty, string.Empty);
        }

        string sheetPart = text[..separator].Trim();
        string address = text[(separator + 1)..].Trim();
        string sheet = sheetPart.Length >= 2 && sheetPart[0] == '\'' && sheetPart[^1] == '\''
            ? sheetPart[1..^1].Replace("''", "'", StringComparison.Ordinal)
            : sheetPart;

        return new NameTarget(sheet, address);
    }

    /// <summary>
    /// Records the worksheet protection state the materialiser starts from, so a live failure can
    /// distinguish a write refused by a protected sheet from a refusal with another cause.
    /// </summary>
    /// <param name="workbook">The active workbook.</param>
    /// <remarks>Diagnostic only: it reads two flags and never changes protection.</remarks>
    private void TraceEntryProtection(Excel.Workbook workbook)
    {
        if (_trace is null)
        {
            return;
        }

        string state = workbook.ActiveSheet is Excel._Worksheet sheet
            ? "contents=" + sheet.ProtectContents + " shapes=" + sheet.ProtectDrawingObjects
            : "unreadable";
        _trace.Invoke("gantt.typeoptions ensure entry " + state);
    }

    private static Excel.Name? FindName(Excel.Names names, string nameText)
    {
        int count = names.Count;
        for (int index = 1; index <= count; index++)
        {
            Excel.Name candidate = names.Item(index);
            if (string.Equals(candidate.Name, nameText, StringComparison.OrdinalIgnoreCase))
            {
                return candidate;
            }
        }

        return null;
    }

    private static void SetName(
        Excel.Names names,
        string nameText,
        string refersTo,
        Action<string>? trace = null)
    {
        Excel.Name? existing = FindName(names, nameText);
        if (existing is null)
        {
            trace?.Invoke("gantt.typeoptions name add");
            _ = names.Add(nameText, refersTo);
        }
        else
        {
            trace?.Invoke("gantt.typeoptions name set-refers-to");
            existing.RefersTo = refersTo;
        }
    }

    private static Excel.Worksheet? FindSheet(Excel.Sheets sheets, string name)
    {
        int count = sheets.Count;
        for (int index = 1; index <= count; index++)
        {
            if (sheets[index] is Excel.Worksheet sheet
                && string.Equals(sheet.Name, name, StringComparison.OrdinalIgnoreCase))
            {
                return sheet;
            }
        }

        return null;
    }

    private static Excel.Worksheet? FindTableSheet(Excel.Sheets sheets, string tableName)
    {
        int count = sheets.Count;
        for (int index = 1; index <= count; index++)
        {
            if (sheets[index] is Excel.Worksheet sheet && FindTable(sheet, tableName) is not null)
            {
                return sheet;
            }
        }

        return null;
    }

    private static Excel.ListObject? FindTable(Excel.Worksheet sheet, string name)
    {
        Excel.ListObjects objects = sheet.ListObjects;
        int count = objects.Count;
        for (int index = 1; index <= count; index++)
        {
            Excel.ListObject table = objects[index];
            if (string.Equals(table.Name, name, StringComparison.OrdinalIgnoreCase))
            {
                return table;
            }
        }

        return null;
    }

    private static Excel.ListColumn? FindColumn(Excel.ListObject table, string name)
    {
        Excel.ListColumns columns = table.ListColumns;
        int count = columns.Count;
        for (int index = 1; index <= count; index++)
        {
            Excel.ListColumn column = columns[index];
            if (string.Equals(column.Name, name, StringComparison.Ordinal))
            {
                return column;
            }
        }

        return null;
    }
}
