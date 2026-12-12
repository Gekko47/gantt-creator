using System.Globalization;
using GanttCreator.Core;
using Microsoft.Office.Interop.Excel;
using Excel = Microsoft.Office.Interop.Excel;

namespace GanttCreator.Office;

public partial class ExcelWorkbookInitialiser
{
    /// <summary>
    /// Rolls back every mutation above when the catalogue writer returns a
    /// typed refusal: the configuration sheet (with any part-written
    /// catalogues), the data table, and the header row. The plot anchor was
    /// not written yet, so there is nothing to roll back there.
    /// </summary>
    /// <param name="target">The Gantt worksheet.</param>
    /// <param name="sheets">The workbook's sheets.</param>
    /// <param name="catalogueOutcome">The refusing catalogue outcome (for parity, not surfaced).</param>
    /// <param name="wroteHeader">Whether the header row was written.</param>
    /// <param name="createdTable">Whether the data table was created.</param>
    /// <param name="createdConfigSheet">Whether the configuration sheet was created.</param>
    /// <param name="createdDataTable">
    /// The table returned by <see cref="AddDataTable"/>, so a table that never received
    /// its name is still removed rather than looked up and missed.
    /// </param>
    private void RollBackForCatalogueRefusal(
        Worksheet target,
        Sheets sheets,
        ConfigWriteOutcome catalogueOutcome,
        bool wroteHeader,
        bool createdTable,
        bool createdConfigSheet,
        ListObject? createdDataTable)
    {
        // The refusal is translated by the caller; the parameter keeps the
        // refusal's evidence attached to the rollback for debugging.
        _ = catalogueOutcome;
        if (createdConfigSheet)
        {
            RollBackConfigurationSheet(sheets);
        }

        if (createdTable)
        {
            RollBackDataTable(target, createdDataTable);
        }

        if (wroteHeader)
        {
            RollBackHeaderRow(target);
        }
    }

    /// <summary>
    /// Deletes a newly-created worksheet that must not persist because
    /// protection would block later writes. Called only on the create path
    /// after the sheet has been added but before any content is written.
    /// </summary>
    /// <param name="target">The worksheet to remove.</param>
    private void RollBackCreatedSheet(Worksheet target)
    {
        if (_application is null)
        {
            return;
        }
        bool original = _application.DisplayAlerts;
        try
        {
            _application.DisplayAlerts = false;
            target.Delete();
        }
        catch (System.Runtime.InteropServices.COMException)
        {
            // Best-effort, like every rollback in this class: a host
            // that refuses the deletion must not replace the typed
            // refusal this rollback is part of with a raw COM error.
        }
        finally
        {
            _application.DisplayAlerts = original;
        }
    }

    /// <summary>
    /// Removes the plot-anchor defined name that <see cref="WritePlotAnchorName"/>
    /// created on <paramref name="target"/>. No-op when the name does not exist.
    /// </summary>
    /// <param name="target">The Gantt worksheet.</param>
    /// <remarks>
    /// <para>
    /// <b>Why this is not <c>static</c> any more.</b> The name lookup is the
    /// <c>Names.Item</c> parameterised property — the same COM shape as
    /// <c>Sheets.Item</c> and <c>ListObjects.Item</c>, which this class already exposes
    /// as <c>internal virtual</c> seams for exactly this reason. It was the one such
    /// call in the rollback path that was made inline, so the TypeOptions rollback could
    /// not be exercised at all: the refusing path threw a <see cref="NullReferenceException"/>
    /// under a Moq proxy, which is neither the production outcome nor the one the
    /// <c>COMException</c> catch models.
    /// </para>
    /// <para>
    /// The lookup is also null-tolerant now. Excel throws for a name that does not exist
    /// (caught below), but the documented contract is "no-op when the name does not
    /// exist", and a null answer is that case rather than an exception.
    /// </para>
    /// </remarks>
    private void RollBackPlotAnchorName(Worksheet target)
    {
        try
        {
            Names names = target.Names;
            Name? name = FindName(names, GanttWorkbookContract.PlotAnchorDefinedName);
            name?.Delete();
        }
        catch (System.Runtime.InteropServices.COMException)
        {
            // The defined name may not exist; nothing to roll back.
        }
    }

    /// <summary>
    /// Returns the sheet-scoped defined name with the given text, or
    /// <see langword="null"/> when the sheet carries none. Test seam over the COM
    /// parameterised <c>Names.Item</c> property.
    /// </summary>
    /// <param name="names">The worksheet's sheet-scoped names.</param>
    /// <param name="nameText">The defined name to resolve.</param>
    /// <returns>The resolved name, or <see langword="null"/>.</returns>
    internal virtual Name? FindName(Names names, string nameText)
    {
        ArgumentNullException.ThrowIfNull(names);
        return names.Item(nameText);
    }

    /// <summary>
    /// Deletes the configuration worksheet named
    /// <c>GanttWorkbookContract.ConfigSheetName</c>, if it exists. Used to roll
    /// back <see cref="CreateConfigurationSheet"/> when a later mutation fails.
    /// </summary>
    /// <param name="sheets">The workbook's sheets.</param>
    private void RollBackConfigurationSheet(Sheets sheets)
    {
        if (_application is null)
        {
            return;
        }
        bool original = _application.DisplayAlerts;
        try
        {
            _application.DisplayAlerts = false;
            int count = sheets.Count;
            for (int index = 1; index <= count; index++)
            {
                object sheet = GetSheetAt(sheets, index);
                string sheetName = sheet switch
                {
                    Worksheet worksheet => worksheet.Name,
                    _ => (string)sheet.GetType().InvokeMember(
                        "Name",
                        System.Reflection.BindingFlags.GetProperty,
                        null,
                        sheet,
                        null,
                        CultureInfo.InvariantCulture)!,
                };
                if (GanttWorkbookContract.IsConfigSheetName(sheetName))
                {
                    if (sheet is Worksheet configSheet)
                    {
                        configSheet.Delete();
                    }

                    break;
                }
            }
        }
        catch (System.Runtime.InteropServices.COMException)
        {
            // Best-effort, like RollBackDataTable: a host that refuses
            // the configuration sheet's deletion must not mask the
            // exception that triggered the rollback -- the `throw;` in
            // Initialise's catch block carries that original exception
            // to the command boundary, which logs it -- and must not
            // abort the table, header, and title rollbacks after it.
        }
        finally
        {
            _application.DisplayAlerts = original;
        }
    }

    /// <summary>
    /// Deletes the add-in's own table on <paramref name="target"/>. Used to roll back
    /// <see cref="AddDataTable"/> when a later mutation fails.
    /// </summary>
    /// <param name="target">The Gantt worksheet.</param>
    /// <param name="created">
    /// The table returned by <see cref="AddDataTable"/>, or <see langword="null"/> to
    /// look the table up by name.
    /// </param>
    /// <remarks>
    /// <para>
    /// The reference is what makes a PARTIAL table removable. The lookup matches on
    /// <c>GanttTableSchema.TableName</c>, so a table whose rename never landed -- still
    /// carrying a host-assigned name -- is invisible to it, and the rollback would
    /// silently keep it. That is the exact state a refused
    /// <c>table.Name</c> write leaves behind, and it is what makes a retry then meet a
    /// table the user never asked for.
    /// </para>
    /// <para>
    /// The lookup remains the fallback for the callers that reach this without a
    /// reference, so the behaviour is unchanged where the table is fully named.
    /// </para>
    /// </remarks>
    private void RollBackDataTable(Worksheet target, ListObject? created = null)
    {
        if (_application is null)
        {
            return;
        }
        bool original = _application.DisplayAlerts;
        try
        {
            _application.DisplayAlerts = false;

            // Unhide before deleting: deleting the table does not unhide the
            // worksheet column behind it, so restoring afterwards would find no
            // table to read the columns from and would leave the user's engine
            // columns hidden after a refused Initialise.
            if ((created ?? FindDataTable(target)) is { } owned)
            {
                RestoreColumnVisibility(owned);
                owned.Delete();
            }
        }
        catch (System.Runtime.InteropServices.COMException)
        {
            // The table may already have been removed; nothing to roll back.
        }
        finally
        {
            _application.DisplayAlerts = original;
        }
    }

    /// <summary>
    /// Clears the header row content written by <see cref="WriteHeaderRow"/> on
    /// <paramref name="target"/> and unhides the columns it hid. Used to roll back
    /// the header row when a later mutation fails.
    /// </summary>
    /// <param name="target">The Gantt worksheet.</param>
    /// <remarks>
    /// The hidden state is restored because hiding a column is a <em>worksheet</em>
    /// change that outlives the table: deleting the table (see
    /// <see cref="RollBackDataTable"/>) does not unhide the worksheet column behind it.
    /// Rolling back the table and the header while leaving eleven engine columns hidden
    /// would leave the user's sheet altered after a refused Initialise, which is
    /// exactly the zero-mutation guarantee the refusals promise.
    /// </remarks>
    private void RollBackHeaderRow(Worksheet target)
    {
        // First, and unconditionally: the engine columns are now hidden BEFORE the header
        // is written, so a failure at that write or at the Add leaves no table for
        // RestoreColumnVisibility to find. Unhiding the schema's hidden set here is what
        // keeps the zero-mutation promise on that path too.
        RestoreSchemaHiddenColumns(target);

        try
        {
            Excel.Range headerRange = GetHeaderRange(
                target,
                GanttTableSchema.Default.Columns.Count);
            headerRange.ClearContents();
        }
        catch (System.Runtime.InteropServices.COMException)
        {
            // Best-effort: a host that refuses the clear must not
            // mask the original exception nor abort the remaining
            // rollbacks.
        }

        // Best-effort: the table may already have been deleted by the preceding
        // rollback, in which case RollBackDataTable restored the visibility already.
        if (FindDataTable(target) is { } remaining)
        {
            RestoreColumnVisibility(remaining);
        }
    }

    /// <summary>
    /// Unhides every column of <paramref name="table"/>, undoing
    /// <see cref="ApplyColumnPresentation"/>. Every column is restored to visible
    /// because a schema column that is visible to the user must be visible, and one
    /// hidden by the failed attempt is an artefact of that attempt rather than
    /// something the user chose.
    /// </summary>
    /// <remarks>
    /// Takes <paramref name="table"/> rather than re-finding it: on the
    /// <see cref="RollBackDataTable"/> path the table is deleted immediately after
    /// this runs, so a second lookup would have nothing to find, and on the
    /// <see cref="RollBackHeaderRow"/> path the table has already been deleted.
    /// </remarks>
    private void RestoreColumnVisibility(ListObject table)
    {
        // The table may already have been removed, or the host may refuse the read.
        // Either way there is no add-in-owned visibility left to restore, and a
        // rollback must not throw over a best-effort restore.
        try
        {
            ListColumns listColumns = GetTableColumns(table);
            int count = listColumns.Count;
            for (int columnIndex = 1; columnIndex <= count; columnIndex++)
            {
                ListColumn column = GetColumnAt(listColumns, columnIndex);
                Excel.Range columnRange = column.Range;
                Excel.Range entireColumn = GetEntireColumn(columnRange);
                if (ReadHiddenFlag(entireColumn))
                {
                    entireColumn.Hidden = false;
                }
            }
        }
        catch (System.Runtime.InteropServices.COMException)
        {
            // The table is gone or the host refused the read; there is no
            // add-in-owned visibility left to restore.
        }
    }

    /// <summary>
    /// Creates the configuration worksheet directly after the Gantt sheet,
    /// names it from the Core contract, and sets <c>xlSheetVeryHidden</c>.
    /// </summary>
    /// <param name="sheets">The workbook's sheets.</param>
    /// <param name="target">The Gantt worksheet the config sheet follows.</param>
    private static void CreateConfigurationSheet(Sheets sheets, Worksheet target)
    {
        Worksheet config = (Worksheet)sheets.Add(After: target);
        config.Name = GanttWorkbookContract.ConfigSheetName;
        config.Visible = XlSheetVisibility.xlSheetVeryHidden;
    }

}
