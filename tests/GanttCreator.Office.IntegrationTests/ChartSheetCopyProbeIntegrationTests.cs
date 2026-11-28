using System.Globalization;
using System.Runtime.InteropServices;
using System.Text.Json;
using GanttCreator.Core;
using GanttCreator.Office;
using Xunit.Abstractions;
using Excel = Microsoft.Office.Interop.Excel;

namespace GanttCreator.Office.IntegrationTests;

/// <summary>
/// R11.3a: records the four host facts a chart-sheet duplicate depends on (ADR-0078).
/// </summary>
/// <remarks>
/// <para>
/// <b>The question.</b> The Microsoft references document where <c>Worksheet.Copy</c> places
/// the copy and that it retains <c>Name</c>/<c>CodeName</c>; they say nothing about list
/// objects, worksheet-scoped defined names, data validation, protection, or a VeryHidden
/// source. Those answers choose the duplicate command's strategy, so they are measured here
/// rather than assumed in the ADR.
/// </para>
/// <para>
/// <b>What this test asserts.</b> Only that the workbook was created, initialised, and still
/// carries at least the sheets it started with. Every host observation is <em>recorded</em>,
/// never asserted: a surprising answer is the probe's output, and a failing assertion would
/// turn a legitimate answer into a red gate. The matrix is read from
/// <c>ITestOutputHelper</c> and, when the environment variable below names a path, appended
/// there as JSON lines (the evidence folder is git-ignored).
/// </para>
/// <para>
/// Deliberately no <c>RegisterXll</c>: the packed add-in's scheduler would refresh the sheet
/// underneath these observations. The workbook is scratch and is discarded by the fixture.
/// </para>
/// </remarks>
public class ChartSheetCopyProbeIntegrationTests(ITestOutputHelper output)
{
    /// <summary>Environment variable naming the JSON-lines evidence file, when one is wanted.</summary>
    internal const string EvidencePathVariable = "GANTTCREATOR_MULTICHART_PROBE_EVIDENCE_PATH";

    private readonly ITestOutputHelper _output = output;

    [Trait("Category", "OfficeIntegration")]
    [Fact]
    public async Task Copies_of_a_protected_chart_sheet_record_their_table_names_names_and_visibility()
    {
        var fixture = new OfficeFixture();
        try
        {
            await fixture.InitializeAsync().ConfigureAwait(true);

            using var scope = new OfficeFixture.ComScope();
            Excel.Workbook workbook = scope.Track(fixture.CreateWorkbook());
            Assert.True(new ExcelWorkbookInitialiser(fixture.Excel).Initialise().Succeeded);

            Excel.Worksheet source = (Excel.Worksheet)scope.Track(
                workbook.Sheets[GanttWorkbookContract.GanttSheetLabel]);
            int sheetsBefore = workbook.Sheets.Count;

            // Initialise does not protect by itself; the refresh's arming pass does. F1 asks
            // about the shipped state, so the probe applies the product's protection shape
            // first: DrawingObjects and Contents, UserInterfaceOnly, no password (ADR-0055).
            source.Protect(Type.Missing, true, true, Type.Missing, true);
            Record("claim", "sourceProtected", source.ProtectContents);

            // ---- F1: copying a PROTECTED chart sheet ----
            string copyOutcome;
            try
            {
                source.Copy(Type.Missing, source);
                copyOutcome = "copied";
            }
            catch (COMException ex)
            {
                copyOutcome = "com:" + ex.HResult.ToString("X8", CultureInfo.InvariantCulture);
            }

            Record("F1", "copyOutcome", copyOutcome);
            Assert.True(
                workbook.Sheets.Count >= sheetsBefore,
                "The probe must not lose sheets; the copy outcome is recorded, not asserted.");

            if (!string.Equals(copyOutcome, "copied", StringComparison.Ordinal))
            {
                // Nothing further can be observed; the recorded outcome is the answer.
                return;
            }

            Excel.Worksheet? copy = workbook.ActiveSheet as Excel.Worksheet;
            if (copy is null || ReferenceEquals(copy, source))
            {
                Record("F1", "activeSheetIsTheCopy", false);
                return;
            }

            Record("F1", "copyProtected", copy.ProtectContents);
            Record("F1", "copyName", copy.Name);

            // ---- F2: what Excel did to the copied table name ----
            RecordListObjects(copy);

            // ---- F3: which sheet-scoped defined names travelled ----
            RecordNames(copy);

            // ---- Bonus: shapes and the Type column's validation ----
            RecordShapes(copy);
            RecordTypeValidation(copy);

            // ---- F4: copying a VeryHidden sheet ----
            RecordVeryHiddenCopy(workbook, scope);
        }
        finally
        {
            await fixture.DisposeAsync().ConfigureAwait(true);
        }
    }

    private void RecordListObjects(Excel.Worksheet copy)
    {
        Excel.ListObjects tables = copy.ListObjects;
        Record("F2", "listObjectCount", tables.Count);

        for (int index = 1; index <= tables.Count; index++)
        {
            object? table = tables[index];
            try
            {
                if (table is Excel.ListObject located)
                {
                    Record("F2", "tableName" + index.ToString(CultureInfo.InvariantCulture), located.Name);
                    Record(
                        "F2",
                        "tableMatchesScheme" + index.ToString(CultureInfo.InvariantCulture),
                        GanttChartContract.IsDataTableName(located.Name));
                }
            }
            finally
            {
                Release(table);
            }
        }

        Release(tables);
    }

    private void RecordNames(Excel.Worksheet copy)
    {
        Excel.Names names = copy.Names;
        Record("F3", "sheetScopedNameCount", names.Count);
        bool plotAnchor = false;
        bool chartId = false;

        for (int index = 1; index <= names.Count; index++)
        {
            object? name = names.Item(index);
            try
            {
                if (name is Excel.Name located)
                {
                    string suffix = index.ToString(CultureInfo.InvariantCulture);
                    string text = located.Name;
                    Record("F3", "name" + suffix, text);
                    Record("F3", "nameRefersTo" + suffix, located.RefersTo);
                    plotAnchor |= GanttWorkbookContract.IsPlotAnchorName(text);
                    chartId |= GanttWorkbookContract.IsChartIdName(text);
                }
            }
            finally
            {
                Release(name);
            }
        }

        Record("F3", "plotAnchorTravelled", plotAnchor);
        Record("F3", "chartIdTravelled", chartId);
        Release(names);
    }

    private void RecordShapes(Excel.Worksheet copy)
    {
        Excel.Shapes shapes = copy.Shapes;
        Record("bonus", "shapeCount", shapes.Count);

        if (shapes.Count > 0)
        {
            object? first = shapes.Item(1);
            try
            {
                if (first is Excel.Shape shape)
                {
                    Record("bonus", "firstShapeName", shape.Name);
                    Record("bonus", "firstShapeOwnershipTag", shape.AlternativeText);
                }
            }
            finally
            {
                Release(first);
            }
        }

        Release(shapes);
    }

    private void RecordTypeValidation(Excel.Worksheet copy)
    {
        Excel.ListObjects tables = copy.ListObjects;
        try
        {
            if (tables.Count == 0)
            {
                Record("bonus", "typeValidation", "no-table");
                return;
            }

            object? tableProxy = tables[1];
            try
            {
                if (tableProxy is not Excel.ListObject table)
                {
                    Record("bonus", "typeValidation", "no-table");
                    return;
                }

                Excel.ListColumns columns = table.ListColumns;
                try
                {
                    for (int index = 1; index <= columns.Count; index++)
                    {
                        object? columnProxy = columns[index];
                        try
                        {
                            if (columnProxy is Excel.ListColumn column
                                && string.Equals(column.Name, "Type", StringComparison.OrdinalIgnoreCase))
                            {
                                // Validation is materialised on the body cells, so an empty
                                // table has nothing to observe; record that rather than a
                                // host refusal that only means "no body".
                                Excel.Range? body = column.DataBodyRange;
                                if (body is null)
                                {
                                    Record("bonus", "typeValidation", "no-body");
                                    return;
                                }

                                try
                                {
                                    Record("bonus", "typeValidationFormula", body.Validation.Formula1);
                                }
                                catch (COMException ex)
                                {
                                    Record(
                                        "bonus",
                                        "typeValidationFormula",
                                        "com:" + ex.HResult.ToString("X8", CultureInfo.InvariantCulture));
                                }
                                finally
                                {
                                    Release(body);
                                }

                                return;
                            }
                        }
                        finally
                        {
                            Release(columnProxy);
                        }
                    }
                }
                finally
                {
                    Release(columns);
                }

                Record("bonus", "typeValidation", "no-type-column");
            }
            finally
            {
                Release(tableProxy);
            }
        }
        finally
        {
            Release(tables);
        }
    }

    private void RecordVeryHiddenCopy(Excel.Workbook workbook, OfficeFixture.ComScope scope)
    {
        Excel.Worksheet? config = null;
        int count = workbook.Sheets.Count;
        for (int index = 1; index <= count; index++)
        {
            object? sheet = workbook.Sheets[index];
            try
            {
                if (sheet is Excel.Worksheet candidate
                    && GanttWorkbookContract.IsConfigSheetName(candidate.Name))
                {
                    config = (Excel.Worksheet)scope.Track(candidate);
                    break;
                }
            }
            finally
            {
                if (!ReferenceEquals(config, sheet))
                {
                    Release(sheet);
                }
            }
        }

        if (config is null)
        {
            Record("F4", "configSheet", "missing");
            return;
        }

        Record("F4", "sourceVisibility", config.Visible.ToString());
        string outcome;
        try
        {
            config.Copy(Type.Missing, config);
            outcome = "copied";
        }
        catch (COMException ex)
        {
            outcome = "com:" + ex.HResult.ToString("X8", CultureInfo.InvariantCulture);
        }

        Record("F4", "copyOutcome", outcome);
        if (!string.Equals(outcome, "copied", StringComparison.Ordinal))
        {
            return;
        }

        if (workbook.ActiveSheet is Excel.Worksheet copy && !ReferenceEquals(copy, config))
        {
            Record("F4", "copyVisibility", copy.Visible.ToString());
            Record("F4", "copyIsVeryHidden", copy.Visible == Excel.XlSheetVisibility.xlSheetVeryHidden);

            // A VeryHidden sheet cannot be deleted directly; make it hidden first so the
            // scratch workbook is left as it was found.
            try
            {
                copy.Visible = Excel.XlSheetVisibility.xlSheetHidden;
                copy.Delete();
            }
            catch (COMException ex)
            {
                Record("F4", "cleanup", "com:" + ex.HResult.ToString("X8", CultureInfo.InvariantCulture));
            }
        }
    }

    private void Record(string fact, string key, bool value) =>
        Record(fact, key, value ? "true" : "false");

    private void Record(string fact, string key, int value) =>
        Record(fact, key, value.ToString(CultureInfo.InvariantCulture));

    private void Record(string fact, string key, string? value)
    {
        string json = JsonSerializer.Serialize(new { fact, key, value });
        _output.WriteLine(json);

        string? path = Environment.GetEnvironmentVariable(EvidencePathVariable);
        if (!string.IsNullOrEmpty(path))
        {
            File.AppendAllText(path, json + Environment.NewLine);
        }
    }

    private static void Release(object? proxy)
    {
        if (proxy is null || !Marshal.IsComObject(proxy))
        {
            return;
        }

        _ = Marshal.ReleaseComObject(proxy);
    }
}
