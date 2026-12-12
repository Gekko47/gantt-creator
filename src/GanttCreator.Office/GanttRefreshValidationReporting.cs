using System.Globalization;
using GanttCreator.Core;

namespace GanttCreator.Office;

/// <summary>Projects validation issues to highlight targets and reconciles them.</summary>
internal sealed class GanttRefreshValidationReporting
{
    private readonly IRowWarningHighlighter? _rowWarningHighlighter;
    private readonly Action<string>? _trace;

    /// <summary>
    /// Validation issue codes that are genuinely row-level: they affect the
    /// entire row's identity or classification, so the whole row is filled.
    /// Everything else is a cell-level data issue and highlights only the
    /// offending cell.
    /// </summary>
    private static readonly HashSet<string> _rowLevelIssueCodes = new(StringComparer.Ordinal)
    {
        GanttValidationCodes.IdMissingOrMalformed,
        GanttValidationCodes.DuplicateId,
        GanttValidationCodes.UnknownType,
    };

    internal GanttRefreshValidationReporting(IRowWarningHighlighter? rowWarningHighlighter, Action<string>? trace)
    {
        _rowWarningHighlighter = rowWarningHighlighter;
        _trace = trace;
    }

    /// <summary>
    /// Brings the row/cell highlight fills into line with the current validation findings.
    /// Uses <see cref="IRowWarningHighlighter.ReconcileHighlights"/> so only the
    /// minimal set of COM writes is performed: clear addresses that no longer
    /// need highlighting, fill addresses that newly need it, and skip
    /// addresses unchanged from the previous refresh.
    /// </summary>
    /// <param name="issues">The validation issues just found, in deterministic order.</param>
    /// <param name="chart">The chart the fills belong to, or <see langword="null"/> for the default.</param>
    /// <returns>The highlighter's outcome; a success with zero when no highlighter is wired.</returns>
    /// <remarks>
    /// An EMPTY issue list is still passed through rather than skipped, because
    /// <see cref="IRowWarningHighlighter.ReconcileHighlights"/> with an empty list
    /// clears all previous highlights: that is the call that makes a corrected row
    /// lose its fill. Skipping it when the list is empty would leave stale fills
    /// behind.
    /// <para>
    /// Unlike the previous <see cref="IGanttValidationReporter"/>, no
    /// <c>SpecialCells</c> scan is performed — fills are cosmetic cell-interior writes
    /// and L21 is closed.
    /// </para>
    /// </remarks>
    internal GanttValidationReportOutcome ReportValidation(
        IReadOnlyList<GanttValidationIssue> issues,
        GanttChartRef? chart)
    {
        if (_rowWarningHighlighter is null)
        {
            return GanttValidationReportOutcome.Ok(0);
        }

        // Build targets from every current issue and reconcile the entire
        // previous highlight set. A changed-row scope could leave stale
        // highlights on rows whose state was affected by another row's edit.
        IReadOnlyList<int> rowsToConsider = [.. issues
            .Select(i => i.RowNumber)
            .Distinct()
            .Order()];

        List<HighlightTarget> targets = [];
        foreach (int row in rowsToConsider)
        {
            IReadOnlyList<GanttValidationIssue> rowIssues = [.. issues.Where(i => i.RowNumber == row)];

            // A row-level blocking error fills the entire row pastel red.
            bool hasRowLevelError = rowIssues.Any(
                i => i.Severity == GanttValidationSeverity.Error &&
                     _rowLevelIssueCodes.Contains(i.Code));
            if (hasRowLevelError)
            {
                targets.Add(new HighlightTarget(row, null, GanttValidationSeverity.Error));
                continue;
            }

            // Cell-level issues highlight only the offending cell.
            foreach (GanttValidationIssue issue in rowIssues)
            {
                GanttValidationSeverity severity = issue.Severity;
                int columnIndex = ResolveColumnIndex(issue.Field);
                if (columnIndex < 1)
                {
                    // Field not in schema — anchor on the Id column.
                    columnIndex = 1;
                }
                targets.Add(new HighlightTarget(row, columnIndex, severity));
            }
        }

        // Recorded because a coloured cell says "something is wrong" and never why: this turn's
        // report was "the bottom row got error highlighting" with no way to read the finding out of
        // the workbook. One line names every finding, its row and its severity, so the next report
        // names its own cause. Bounded, because a badly damaged table can produce a finding per cell.
        const int MaxLoggedIssues = 12;
        string summary = string.Join(
            ", ",
            issues
                .Take(MaxLoggedIssues)
                .Select(i => string.Create(
                    CultureInfo.InvariantCulture,
                    $"row={i.RowNumber} code={i.Code} sev={i.Severity} field={i.Field}")));
        if (issues.Count > MaxLoggedIssues)
        {
            summary += string.Create(
                CultureInfo.InvariantCulture,
                $", +{issues.Count - MaxLoggedIssues} more");
        }

        TraceRefresh(string.Create(
            CultureInfo.InvariantCulture,
            $"gantt.validation issues={issues.Count} targets={targets.Count} [{summary}]"));

        // Single differential reconciliation: clear stale fills, write new fills,
        // skip unchanged addresses. No full-table clear-then-rewrite.
        return _rowWarningHighlighter.ReconcileHighlights(targets, chart: chart);
    }

    /// <summary>
    /// Resolves the 1-based body-column index for a validation field name,
    /// or -1 when the field is not in the table schema.
    /// </summary>
    private static int ResolveColumnIndex(string fieldName)
    {
        IReadOnlyList<GanttTableColumn> columns = GanttTableSchema.Default.Columns;
        for (int i = 0; i < columns.Count; i++)
        {
            if (string.Equals(columns[i].Name, fieldName, StringComparison.Ordinal))
            {
                return i + 1;
            }
        }
        return -1;
    }

    private void TraceRefresh(string message) => _trace?.Invoke(message);
}
