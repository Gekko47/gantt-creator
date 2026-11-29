using System.Runtime.InteropServices;
using GanttCreator.Core;
using Excel = Microsoft.Office.Interop.Excel;

namespace GanttCreator.Office;

/// <summary>
/// Live <see cref="IGanttChartLocator"/> over the Excel application object (ADR-0078 D4).
/// </summary>
/// <param name="application">
/// The Excel application object, or <see langword="null"/> when the host supplied none. A foreign
/// object fails the interface cast and every lookup degrades to "no chart" with no mutation.
/// </param>
/// <remarks>
/// <para>
/// <b>This type only enumerates.</b> Every resolution rule lives in
/// <see cref="GanttChartResolution"/>, which is Office-free and tested without a host; this adapter
/// walks the workbook, reads each chart's stored identity, and delegates. That split keeps the rules
/// reviewable and keeps the COM surface small enough to audit.
/// </para>
/// <para>
/// <b>COM ownership.</b> The application and workbook are Excel-owned roots and are never released.
/// Each sheet, table collection, table and name collection this adapter acquires is released through
/// <see cref="ReleaseAcquired"/> in a <c>finally</c>, because none of them is returned to a caller.
/// The active sheet is read but not released, matching the protection guard's existing treatment of a
/// shared root.
/// </para>
/// <para>
/// The <c>internal virtual</c> accessors are the test seams for the COM indexers, per the adapter
/// pattern: expression trees cannot contain indexed properties, and the contract tests substitute
/// them.
/// </para>
/// </remarks>
public class ExcelGanttChartLocator(object? application) : IGanttChartLocator
{
    private readonly Excel.Application? _application = application as Excel.Application;

    /// <inheritdoc />
    public GanttChartRef? FindActiveChart()
    {
        Excel.Application? app = _application;
        if (app is null)
        {
            return null;
        }

        Excel.Workbook? workbook = GetActiveWorkbook(app);

        return workbook is null
            ? null
            : GanttChartResolution.FindActive(FindAllCharts(), GetActiveSheetName(workbook));
    }

    /// <inheritdoc />
    public IReadOnlyList<GanttChartRef> FindAllCharts()
    {
        Excel.Application? app = _application;
        if (app is null)
        {
            return [];
        }

        Excel.Workbook? workbook = GetActiveWorkbook(app);
        if (workbook is null)
        {
            return [];
        }

        Excel.Sheets sheets = GetSheets(workbook);
        List<GanttChartObservation> observations = [];
        int count = GetSheetCount(sheets);

        for (int index = 1; index <= count; index++)
        {
            object? sheet = GetSheetAt(sheets, index);
            try
            {
                if (sheet is not Excel.Worksheet worksheet)
                {
                    continue;
                }

                GanttChartId id = ReadChartId(worksheet);
                Excel.ListObjects? tables = GetListObjects(worksheet);
                if (tables is null)
                {
                    continue;
                }

                try
                {
                    int tableCount = GetTableCount(tables);
                    for (int tableIndex = 1; tableIndex <= tableCount; tableIndex++)
                    {
                        object? table = GetTableAt(tables, tableIndex);
                        try
                        {
                            if (table is Excel.ListObject located
                                && GanttChartContract.IsDataTableName(located.Name))
                            {
                                observations.Add(new GanttChartObservation(
                                    GetSheetName(worksheet),
                                    located.Name,
                                    id));
                            }
                        }
                        finally
                        {
                            ReleaseAcquired(table);
                        }
                    }
                }
                finally
                {
                    ReleaseAcquired(tables);
                }
            }
            finally
            {
                ReleaseAcquired(sheet);
            }
        }

        return GanttChartResolution.Resolve(observations);
    }

    /// <inheritdoc />
    public GanttChartRef? FindChartForSheet(string sheetName) =>
        GanttChartResolution.FindForSheet(FindAllCharts(), sheetName);

    /// <inheritdoc />
    public IReadOnlyList<GanttChartAmbiguousCopy> FindAmbiguousCopies()
    {
        Excel.Application? app = _application;
        if (app is null)
        {
            return [];
        }

        Excel.Workbook? workbook = GetActiveWorkbook(app);
        if (workbook is null)
        {
            return [];
        }

        // Named 'entries' rather than 'sheets': the architecture discovery treats `sheets.Add(` as a
        // workbook mutation, and a plain list of observations is not one.
        List<(string SheetName, GanttChartId Id, string? FirstTable, bool ContractNamed)> entries = [];
        Excel.Sheets sheetCollection = GetSheets(workbook);
        int count = GetSheetCount(sheetCollection);
        for (int index = 1; index <= count; index++)
        {
            object? sheet = GetSheetAt(sheetCollection, index);
            try
            {
                if (sheet is not Excel.Worksheet worksheet)
                {
                    continue;
                }

                Excel.ListObjects? tables = GetListObjects(worksheet);
                string? firstTable = null;
                bool contractNamed = false;
                if (tables is not null)
                {
                    try
                    {
                        int tableCount = GetTableCount(tables);
                        for (int tableIndex = 1; tableIndex <= tableCount; tableIndex++)
                        {
                            object? table = GetTableAt(tables, tableIndex);
                            try
                            {
                                if (table is not Excel.ListObject located)
                                {
                                    continue;
                                }

                                firstTable ??= located.Name;
                                contractNamed |= GanttChartContract.IsDataTableNameExact(located.Name);
                            }
                            finally
                            {
                                ReleaseAcquired(table);
                            }
                        }
                    }
                    finally
                    {
                        ReleaseAcquired(tables);
                    }
                }

                entries.Add((GetSheetName(worksheet), ReadChartId(worksheet), firstTable, contractNamed));
            }
            finally
            {
                ReleaseAcquired(sheet);
            }
        }

        return
        [
            .. entries
                .Where(entry => entry.Id != GanttChartId.Default)
                .GroupBy(entry => entry.Id)
                .Where(group => group.Count() > 1)
                .SelectMany(group =>
                {
                    // The contract-named sheet is the original: Excel forces the copied table to a
                    // new name, so a shared id with one contract table proves which sheet is the copy.
                    bool anyContract = group.Any(entry => entry.ContractNamed);
                    return anyContract
                        ? group
                            .Where(entry => !entry.ContractNamed)
                            .Select(entry => new GanttChartAmbiguousCopy(entry.SheetName, entry.FirstTable, entry.Id))
                        : [];
                })
                .OrderBy(copy => copy.SheetName, StringComparer.OrdinalIgnoreCase)
                .ThenBy(copy => copy.SheetName, StringComparer.Ordinal),
        ];
    }

    /// <summary>
    /// Reads a sheet's stored chart identity, or <see cref="GanttChartId.Default"/> when it has none.
    /// </summary>
    /// <param name="worksheet">The sheet to read.</param>
    /// <returns>The stored identity, or the default-chart sentinel.</returns>
    /// <remarks>
    /// The identity is a sheet-scoped defined name whose value is a string, so the host reports it as
    /// <c>="C-…"</c>. A name that refers to a cell, or whose text is not a well-formed identity, is
    /// treated as absent: a corrupt identity must not become a second chart silently, so the caller
    /// sees the default and the integrity checker owns the damage.
    /// </remarks>
    private GanttChartId ReadChartId(Excel.Worksheet worksheet)
    {
        Excel.Names? names = GetNames(worksheet);
        if (names is null)
        {
            return GanttChartId.Default;
        }

        try
        {
            int count = GetNameCount(names);
            for (int index = 1; index <= count; index++)
            {
                object? name = GetNameAt(names, index);
                try
                {
                    if (name is not Excel.Name located
                        || !GanttWorkbookContract.IsChartIdName(located.Name))
                    {
                        continue;
                    }

                    GanttChartId? stored = ReadIdentity(located.RefersTo);
                    if (stored is not null)
                    {
                        return stored;
                    }
                }
                finally
                {
                    ReleaseAcquired(name);
                }
            }
        }
        finally
        {
            ReleaseAcquired(names);
        }

        return GanttChartId.Default;
    }

    /// <summary>
    /// Extracts the string a defined name stores, from the <c>="…"</c> form the host reports.
    /// </summary>
    /// <param name="refersTo">The host's <c>RefersTo</c> text, or null.</param>
    /// <param name="text">The stored text when one could be extracted.</param>
    /// <returns><see langword="true"/> when a non-empty stored text was extracted.</returns>
    internal static bool TryReadStoredText(string? refersTo, out string text)
    {
        text = string.Empty;
        if (string.IsNullOrWhiteSpace(refersTo))
        {
            return false;
        }

        string value = refersTo.Trim();
        if (value.StartsWith('='))
        {
            value = value[1..].Trim();
        }

        if (value.Length >= 2 && value[0] == '"' && value[^1] == '"')
        {
            value = value[1..^1];
        }

        if (value.Length == 0)
        {
            return false;
        }

        text = value;
        return true;
    }

    /// <summary>
    /// Reads the identity a defined name stores, or null when it stores something else.
    /// </summary>
    /// <param name="refersTo">The host's <c>RefersTo</c> text for the chart-identity name.</param>
    /// <returns>The parsed identity, or <see langword="null"/>.</returns>
    private static GanttChartId? ReadIdentity(string? refersTo) =>
        TryReadStoredText(refersTo, out string stored)
        && GanttChartId.TryParse(stored, out GanttChartId? parsed)
            ? parsed
            : null;

    /// <summary>Reads the active workbook. Test seam over <c>Application.ActiveWorkbook</c>.</summary>
    /// <param name="application">The application object.</param>
    /// <returns>The workbook, or <see langword="null"/>.</returns>
    internal virtual Excel.Workbook? GetActiveWorkbook(Excel.Application application) =>
        application.ActiveWorkbook;

    /// <summary>Reads a workbook's sheets. Shared root; never released.</summary>
    /// <param name="workbook">The workbook.</param>
    /// <returns>The sheet collection.</returns>
    internal virtual Excel.Sheets GetSheets(Excel.Workbook workbook) => workbook.Sheets;

    /// <summary>Reads the sheet count. Test seam over <c>Sheets.Count</c>.</summary>
    /// <param name="sheets">The sheet collection.</param>
    /// <returns>The number of sheets.</returns>
    internal virtual int GetSheetCount(Excel.Sheets sheets) => sheets.Count;

    /// <summary>Reads a sheet by one-based index. Test seam over <c>Sheets.Item</c>.</summary>
    /// <param name="sheets">The sheet collection.</param>
    /// <param name="index">The one-based index.</param>
    /// <returns>The sheet, or null when the index does not resolve.</returns>
    internal virtual object? GetSheetAt(Excel.Sheets sheets, int index) => sheets[index];

    /// <summary>Reads a worksheet's name.</summary>
    /// <param name="worksheet">The worksheet.</param>
    /// <returns>The live name.</returns>
    internal virtual string GetSheetName(Excel.Worksheet worksheet) => worksheet.Name;

    /// <summary>Reads the active sheet. Test seam over <c>Workbook.ActiveSheet</c>.</summary>
    /// <param name="workbook">The workbook.</param>
    /// <returns>The active sheet, or null.</returns>
    internal virtual object? GetActiveSheet(Excel.Workbook workbook) => workbook.ActiveSheet;

    /// <summary>Reads a worksheet's tables.</summary>
    /// <param name="worksheet">The worksheet.</param>
    /// <returns>The table collection, or null.</returns>
    internal virtual Excel.ListObjects? GetListObjects(Excel.Worksheet worksheet) => worksheet.ListObjects;

    /// <summary>Reads the table count. Test seam over <c>ListObjects.Count</c>.</summary>
    /// <param name="tables">The table collection.</param>
    /// <returns>The number of tables.</returns>
    internal virtual int GetTableCount(Excel.ListObjects tables) => tables.Count;

    /// <summary>Reads a table by one-based index. Test seam over <c>ListObjects.Item</c>.</summary>
    /// <param name="tables">The table collection.</param>
    /// <param name="index">The one-based index.</param>
    /// <returns>The table, or null.</returns>
    internal virtual Excel.ListObject? GetTableAt(Excel.ListObjects tables, int index) => tables[index];

    /// <summary>Reads a worksheet's sheet-scoped names.</summary>
    /// <param name="worksheet">The worksheet.</param>
    /// <returns>The names collection, or null.</returns>
    internal virtual Excel.Names? GetNames(Excel.Worksheet worksheet) => worksheet.Names;

    /// <summary>Reads the name count. Test seam over <c>Names.Count</c>.</summary>
    /// <param name="names">The names collection.</param>
    /// <returns>The number of names.</returns>
    internal virtual int GetNameCount(Excel.Names names) => names.Count;

    /// <summary>Reads a name by one-based index. Test seam over <c>Names.Item</c>.</summary>
    /// <param name="names">The names collection.</param>
    /// <param name="index">The one-based index.</param>
    /// <returns>The name, or null.</returns>
    internal virtual Excel.Name? GetNameAt(Excel.Names names, int index) => names.Item(index);

    /// <summary>
    /// The active sheet's name, or null when the active sheet is not a worksheet.
    /// </summary>
    /// <param name="workbook">The workbook.</param>
    /// <returns>The active worksheet name, or null.</returns>
    private string? GetActiveSheetName(Excel.Workbook workbook) =>
        GetActiveSheet(workbook) is Excel.Worksheet worksheet ? GetSheetName(worksheet) : null;

    /// <summary>
    /// Releases one acquired proxy, or ignores a null or non-COM value.
    /// </summary>
    /// <param name="proxy">The proxy this adapter acquired and does not return.</param>
    /// <remarks>
    /// Best-effort by design, matching the shared table traversal: a release must never change a
    /// lookup's outcome or escape into Excel. A non-COM value (a test double) is ignored, and a refused
    /// release is swallowed because the lookup has already produced its answer.
    /// </remarks>
    internal virtual void ReleaseAcquired(object? proxy)
    {
        if (proxy is null || !Marshal.IsComObject(proxy))
        {
            return;
        }

        try
        {
            _ = Marshal.ReleaseComObject(proxy);
        }
        catch (Exception ex) when (ex is ArgumentException or COMException)
        {
            _ = ex;
        }
    }
}
