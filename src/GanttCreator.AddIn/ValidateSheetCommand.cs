using GanttCreator.Core;
using GanttCreator.Office;

namespace GanttCreator.AddIn;

/// <summary>
/// The Validate-sheet application command: reads the visible <c>tblGanttData</c>
/// table, validates every row, and surfaces each finding as a cell note on its
/// offending cell — without mutating any cell value or format. The R2.4 read and
/// R2.5 validate pipeline is the first consumer of the row-level error report
/// (work item R2.6).
/// </summary>
/// <remarks>
/// <para>
/// docs/02-ARCHITECTURE.md "Ribbon and commands": no callback contains command
/// logic. This class owns the Validate logic and never touches the Ribbon; the
/// interop boundary stays behind <see cref="IGanttTableReader"/> and
/// <see cref="IGanttValidationReporter"/> (no interop type is named in the
/// AddIn compilation — the CS0433 discipline of
/// <see cref="IExcelApplicationAdapter"/>).
/// </para>
/// <para>
/// The production entry point resolves the live Excel application through
/// Excel-DNA and uses <see cref="CommandErrorDialog.Show"/> for the one summary
/// dialog; both are injectable through the internal overload for contract
/// tests.
/// </para>
/// <para>
/// <b>Validate describes the chart in front of the user (ADR-0078 D7, owner ruling 2026-12-01).</b>
/// The production entry point asks the chart locator which chart the active sheet carries and names it
/// on the read; the chart-less overloads stay as the pre-activation and test seam and name the default
/// chart. Before this ruling the command read the workbook's first table, so a duplicated chart was
/// validated against chart 1's rows.
/// </para>
/// </remarks>
internal static class ValidateSheetCommand
{
    /// <summary>
    /// Runs the Validate command for the current Excel session: the production
    /// reader and reporter over <c>ExcelDnaUtil.Application</c>, and the typed
    /// refusals shown in the error dialog. Runs on the Excel main STA thread (the
    /// Ribbon <c>onAction</c> thread).
    /// </summary>
    /// <remarks>
    /// The chart comes from the locator, which owns "which chart is on this sheet". A null here means
    /// the active sheet carries no chart — the ribbon disables the control in that state, so this is a
    /// programmatic invocation and gets the one message every other refusal gets.
    /// </remarks>
    internal static void RunForExcel()
    {
        object? application = ExcelDna.Integration.ExcelDnaUtil.Application;
        if (new ExcelGanttChartLocator(application).FindActiveChart() is not { } chart)
        {
            CommandErrorDialog.Show(
                "Validate needs a Gantt chart sheet: the active sheet does not carry a Gantt chart.");
            return;
        }

        Run(
            new ExcelGanttTableReader(application),
            chart,
            new ExcelConfigCatalogueReader(application),
            new ExcelGanttValidationReporter(
                application,
                new ExcelWorksheetProtectionGuard(application)),
            CommandErrorDialog.Show);
    }

    /// <summary>
    /// Runs one validate pass against injected reader/reporter ports and a
    /// presenter. A read refusal surfaces exactly one actionable message; a
    /// successful pass surfaces exactly one summary message; a failed presenter
    /// degrades to no dialog (CA1031-guarded, identical to
    /// <see cref="InitialiseSheetCommand"/>).
    /// </summary>
    /// <param name="reader">The table-read port.</param>
    /// <param name="reporter">The validation-report port.</param>
    /// <param name="presenter">Receives the translated message.</param>
    /// <exception cref="ArgumentNullException">A dependency is <see lang="null"/>.</exception>
    internal static void Run(
        IGanttTableReader reader,
        IGanttValidationReporter reporter,
        Action<string> presenter) =>
        Run(reader, GanttChartContract.DefaultChart, null, reporter, presenter);

    /// <summary>
    /// Runs one validate pass against the workbook's DEFAULT chart, with an optional validated style
    /// registry. The pre-activation and test seam; a live session names the active chart through the
    /// overload below.
    /// </summary>
    /// <param name="reader">The table-read port.</param>
    /// <param name="catalogueReader">The optional style-catalogue read port.</param>
    /// <param name="reporter">The validation-report port.</param>
    /// <param name="presenter">Receives the translated message.</param>
    internal static void Run(
        IGanttTableReader reader,
        IConfigCatalogueReader? catalogueReader,
        IGanttValidationReporter reporter,
        Action<string> presenter) =>
        Run(reader, GanttChartContract.DefaultChart, catalogueReader, reporter, presenter);

    /// <summary>
    /// Runs one validate pass against <paramref name="chart"/>, with an optional validated style
    /// registry.
    /// </summary>
    /// <param name="reader">The table-read port.</param>
    /// <param name="chart">The chart this pass describes.</param>
    /// <param name="catalogueReader">The optional style-catalogue read port.</param>
    /// <param name="reporter">The validation-report port.</param>
    /// <param name="presenter">Receives the translated message.</param>
    internal static void Run(
        IGanttTableReader reader,
        GanttChartRef chart,
        IConfigCatalogueReader? catalogueReader,
        IGanttValidationReporter reporter,
        Action<string> presenter)
    {
        ArgumentNullException.ThrowIfNull(reader);
        ArgumentNullException.ThrowIfNull(chart);
        ArgumentNullException.ThrowIfNull(reporter);
        ArgumentNullException.ThrowIfNull(presenter);

        // ADR-0078 D7 (owner ruling 2026-12-01): the pass describes the chart it was given, so a
        // duplicated chart is validated against its own rows. The chart-less overloads above name the
        // default chart for the pre-activation and test seam.
        GanttTableReadOutcome read = reader.Read(chart);
        if (!read.Succeeded)
        {
            CommandBoundary.SafePresent(presenter, TranslateReadRefusal(read.Refusal!.Value));
            return;
        }

        GanttStyleRegistry? styles = null;
        if (catalogueReader is not null)
        {
            ConfigReadOutcome catalogue = catalogueReader.Read();
            if (!catalogue.Succeeded)
            {
                CommandBoundary.SafePresent(presenter, TranslateCatalogueRefusal(catalogue.Refusal!.Value));
                return;
            }

            styles = catalogue.Styles;
        }

        GanttValidationOutcome validation = GanttRowValidator.Validate(read.Rows, styles);
        GanttValidationReportOutcome report = reporter.Report(validation.Issues);
        if (!report.Succeeded)
        {
            CommandBoundary.SafePresent(presenter, TranslateReportRefusal(report.Refusal!.Value));
            return;
        }

        CommandBoundary.SafePresent(presenter, SummaryMessage(validation.Issues, report.NotesWritten));
    }

    /// <summary>
    /// Translates a table-read refusal to a user-safe message. The message is
    /// actionable and names the situation the user can act on; it never contains
    /// schedule content or technical detail.
    /// </summary>
    /// <param name="refusal">The read refusal reason.</param>
    /// <returns>The user-safe message.</returns>
    internal static string TranslateReadRefusal(GanttTableReadRefusalReason refusal) => refusal switch
    {
        GanttTableReadRefusalReason.NoActiveWorkbook =>
            "Gantt Creator needs an open workbook. Open a workbook, then run Validate again.",
        GanttTableReadRefusalReason.TableMissing =>
            "Validate could not find a table named tblGanttData on the active sheet. Run Initialise sheet first.",
        GanttTableReadRefusalReason.TableUnreadable =>
            "Validate found tblGanttData but its columns no longer match the Gantt Creator schema. Run Fix to repair the table.",
        GanttTableReadRefusalReason.DateSystemUnsupported =>
            "This workbook uses the 1904 date system, which Gantt Creator does not support. Use a 1900-date workbook and run Validate again.",
        _ => "Validate could not run. Try again; if it keeps failing, see the Diagnostics dialog.",
    };

    /// <summary>Translates a configuration-catalogue refusal to a safe message.</summary>
    /// <param name="refusal">The catalogue refusal.</param>
    /// <returns>The user-safe message.</returns>
    internal static string TranslateCatalogueRefusal(ConfigReadRefusalReason refusal) => refusal switch
    {
        ConfigReadRefusalReason.NoActiveWorkbook =>
            "Gantt Creator needs an open workbook. Open a workbook, then run Validate again.",
        ConfigReadRefusalReason.ConfigSheetMissing =>
            "Validate could not find the Gantt Creator configuration. Run Initialise sheet first.",
        ConfigReadRefusalReason.TableMissing =>
            "Validate could not find the Gantt Creator configuration tables. Run Initialise sheet first.",
        ConfigReadRefusalReason.CatalogueHashMismatch =>
            "The Gantt Creator configuration is out of date. Repair or recreate it, then run Validate again.",
        ConfigReadRefusalReason.BadColourFormat =>
            "Validate found an invalid named-style colour. Repair the configuration and run Validate again.",
        ConfigReadRefusalReason.CatalogueMismatch =>
            "The Gantt Creator configuration does not match this add-in. Repair or recreate it, then run Validate again.",
        ConfigReadRefusalReason.RowCountMismatch =>
            "The Gantt Creator configuration is incomplete. Repair or recreate it, then run Validate again.",
        ConfigReadRefusalReason.HeaderMismatch =>
            "The Gantt Creator configuration is incomplete. Repair or recreate it, then run Validate again.",
        ConfigReadRefusalReason.ValueOutOfRange =>
            "The Gantt Creator configuration contains an invalid value. Repair or recreate it, then run Validate again.",
        _ => "Validate could not read the Gantt Creator configuration. See the Diagnostics dialog.",
    };

    /// <summary>
    /// Translates a report-write refusal to a user-safe message.
    /// </summary>
    /// <param name="refusal">The report refusal reason.</param>
    /// <returns>The user-safe message.</returns>
    internal static string TranslateReportRefusal(GanttValidationReportRefusalReason refusal) => refusal switch
    {
        GanttValidationReportRefusalReason.NoActiveWorkbook =>
            "Gantt Creator needs an active workbook to write validation notes. Open a workbook and try again.",
        GanttValidationReportRefusalReason.TableMissing =>
            "Validate could not locate tblGanttData to write onto. Run Initialise sheet first.",
        GanttValidationReportRefusalReason.TargetProtected =>
            "The worksheet or workbook is protected, so validation notes were not changed. Remove protection and run Validate again.",
        _ => "Validate could not write the notes. Try again; if it keeps failing, see the Diagnostics dialog.",
    };

    /// <summary>
    /// Builds the single summary message shown after a successful validation +
    /// report pass: counts only, never schedule content.
    /// </summary>
    /// <param name="issues">The issues reported (for counts).</param>
    /// <param name="notesWritten">The number of cell notes written.</param>
    /// <returns>The summary message.</returns>
    internal static string SummaryMessage(IReadOnlyList<GanttValidationIssue> issues, int notesWritten)
    {
        int errors = 0;
        int warnings = 0;
        foreach (GanttValidationIssue issue in issues)
        {
            if (issue.Severity == GanttValidationSeverity.Error)
            {
                errors++;
            }
            else
            {
                warnings++;
            }
        }

        return errors == 0 && warnings == 0
            ? "Validation complete: all rows valid."
            : string.Format(
                System.Globalization.CultureInfo.CurrentCulture,
                "Validation complete: {0} error(s) and {1} warning(s) on tblGanttData; {2} note(s) written.",
                errors,
                warnings,
                notesWritten);
    }
}
