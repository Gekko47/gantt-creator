using System.Globalization;
using GanttCreator.Core;
using GanttCreator.Office;

namespace GanttCreator.AddIn;

/// <summary>Settings persistence for the ribbon plot settings, extracted from <see cref="RibbonStateService"/>.</summary>
internal sealed class RibbonSettingsPersistence
{
    private readonly Func<RibbonState> _state;
    private readonly Func<IConfigCatalogueWriter?> _catalogueWriter;
    private readonly Action<string> _writeTechnicalRecord;
    private readonly Action<string> _presentWarning;
    private readonly Action _scheduleAutomaticRefresh;
    private readonly Func<GanttChartRef?> _activeChart;

    internal RibbonSettingsPersistence(
        Func<RibbonState> state,
        Func<IConfigCatalogueWriter?> catalogueWriter,
        Action<string> writeTechnicalRecord,
        Action<string> presentWarning,
        Action scheduleAutomaticRefresh,
        Func<GanttChartRef?> activeChart)
    {
        _state = state;
        _catalogueWriter = catalogueWriter;
        _writeTechnicalRecord = writeTechnicalRecord;
        _presentWarning = presentWarning;
        _scheduleAutomaticRefresh = scheduleAutomaticRefresh;
        _activeChart = activeChart;
    }

    /// <summary>
    /// Persists the four plot-range keys through the injected catalogue writer
    /// and schedules the coalesced pass on success.
    /// </summary>
    /// <returns>
    /// <see langword="true"/> when the in-memory state may stand — either the
    /// write succeeded or there is no writer to refuse it; <see langword="false"/>
    /// when the caller must restore the row it was about to commit.
    /// </returns>
    /// <remarks>
    /// <para>
    /// R5.1a V2: only the four plot keys are sent. The writer merges supplied
    /// keys over the table's current values, so a plot commit can no longer
    /// overwrite a newer workbook margin, scale or preset with stale session
    /// state. The payload size costs nothing either way, because the writer
    /// rewrites the whole settings table from the catalogue key set.
    /// </para>
    /// <para>
    /// R5.1a V3: a refusal is an expected outcome, not an exception. The caller
    /// restores the row and the user gets one actionable message, so the box
    /// never shows a date the workbook does not hold.
    /// </para>
    /// <para>
    /// The stored explicit dates persist even while their end is AUTO, so they
    /// survive the round trip and are restored on return to explicit; the
    /// Refresh pipeline still treats an AUTO end as data-derived and ignores its
    /// date text, so persisting it cannot blend the modes.
    /// </para>
    /// </remarks>
    internal bool TryPersistPlotRange()
    {
        RibbonState state = _state();
        string startMode = state.PlotStartAuto ? nameof(PlotRangeMode.DataRange) : nameof(PlotRangeMode.Explicit);
        string finishMode = state.PlotFinishAuto ? nameof(PlotRangeMode.DataRange) : nameof(PlotRangeMode.Explicit);

        // Validate before persisting so invalid settings never reach the workbook.
        try
        {
            PlotRangeResolver.ValidateSettings(new PlotRangeSettings
            {
                StartMode = startMode,
                FinishMode = finishMode,
                StartDate = state.PlotStartDate,
                FinishDate = state.PlotFinishDate,
            });
        }
        catch (ArgumentException exception)
        {
            // A hand-edited workbook can hold Explicit mode with no date. Report
            // it as the row's own warning instead of letting the command
            // boundary translate it into an operation-id error dialog.
            _presentWarning($"{exception.Message} The previous value has been kept.");
            return false;
        }

        return TryWriteSettings(new Dictionary<string, string>(StringComparer.Ordinal)
        {
            ["PlotStartMode"] = startMode,
            ["PlotFinishMode"] = finishMode,
            ["PlotStartDate"] = state.PlotStartDate,
            ["PlotFinishDate"] = state.PlotFinishDate,
        });
    }

    /// <summary>
    /// Persists the five R5.2 layout keys through the injected catalogue writer.
    /// </summary>
    /// <returns>Whether the in-memory state may stand.</returns>
    /// <remarks>
    /// Kept apart from <see cref="TryPersistPlotRange"/> so a layout edit writes
    /// only the layout keys and a date edit writes only the dates: each commit
    /// leaves the other group's workbook values untouched.
    /// </remarks>
    internal bool TryPersistPlotLayout() =>
        TryWriteSettings(new Dictionary<string, string>(StringComparer.Ordinal)
        {
            ["TimeScale"] = _state().TimeScale.ToString(),
            // The month band carries two label forms (MM and MMM), so the
            // format is the user's stored selection rather than a derivation
            // of the scale. The pair is kept compatible by the setter and by
            // the load path (both normalise through
            // GanttChartSettings.IsCompatible), so persisting the selection
            // cannot write a pair the catalogue reader refuses.
            ["PeriodLabelFormat"] = _state().PeriodLabelFormat.ToString(),
            ["Margin"] = _state().Margin.ToString(),
            ["MarginCm"] = _state().MarginCm.ToString("R", CultureInfo.InvariantCulture),
            ["SizePreset"] = _state().Preset?.Key ?? SizePresets.Default.Key,
            ["SizeWidthCm"] = _state().SizeWidthCm.ToString("R", CultureInfo.InvariantCulture),
            ["SizeHeightCm"] = _state().SizeHeightCm.ToString("R", CultureInfo.InvariantCulture),
        });

    /// <summary>
    /// Writes one key set and schedules the coalesced automatic pass on success.
    /// </summary>
    /// <param name="values">The keys to write.</param>
    /// <param name="failureMessage">
    /// The sentence shown when the write is refused, so a duration or calendar refusal does
    /// not claim the plot settings failed.
    /// </param>
    /// <returns>Whether the in-memory state may stand.</returns>
    internal bool TryWriteSettings(
        Dictionary<string, string> values,
        string failureMessage = "The plot settings could not be saved.")
    {
        IConfigCatalogueWriter? writer = _catalogueWriter();
        if (writer is null)
        {
            // No workbook wiring (a headless test, or no initialised sheet): the
            // in-memory state is the whole truth and there is nothing to refuse.
            // Record it so a half-armed session is diagnosable instead of
            // silently not persisting and not scheduling a refresh.
            _writeTechnicalRecord("gantt.settings persist skipped=no-writer");
            return true;
        }

        ConfigWriteOutcome outcome;
        // CA1031: this runs from a ribbon callback, where an escaping exception
        // surfaces as a host error dialog. A write failure is a refusal: the row
        // is restored and the user is told, exactly as for a typed refusal.
#pragma warning disable CA1031
        try
        {
            outcome = WriteSettingsForActiveChart(writer, values);
        }
        catch (Exception exception)
        {
            _writeTechnicalRecord(
                $"gantt.settings persist threw keys={values.Count} type={exception.GetType().FullName}");
            _presentWarning("The plot settings could not be saved. The previous value has been kept.");
            return false;
        }
#pragma warning restore CA1031

        if (outcome.Succeeded)
        {
            _scheduleAutomaticRefresh();
            return true;
        }

        _writeTechnicalRecord(
            string.Create(
                CultureInfo.InvariantCulture,
                $"gantt.settings persist refused keys={values.Count} reason={outcome.Refusal}"));
        _presentWarning(
            $"{failureMessage} ({outcome.Refusal}) The previous value has been kept.");
        return false;
    }

    /// <summary>
    /// Writes one key set to the chart the ribbon is showing.
    /// </summary>
    /// <param name="writer">The catalogue writer to use.</param>
    /// <param name="values">The keys to write.</param>
    /// <returns>The typed outcome. On a refusal nothing was mutated.</returns>
    /// <remarks>
    /// <para>
    /// ADR-0078 D5: a chart-presentation key on a duplicated chart is that chart's override, so
    /// the write goes to <c>tblGanttChartSettings</c> and the first chart's global rows keep their
    /// values. The default chart — and every session with no resolved chart — keeps writing the
    /// global rows, so a one-chart workbook is byte-identical.
    /// </para>
    /// <para>
    /// <see cref="GanttWorkbookSettings.WorkbookGlobalKeys"/> are user preferences, not chart
    /// presentation (owner default 2026-11-28), so they stay in the global rows whichever chart
    /// is active. No current caller mixes the two classes in one payload; if one ever does, the
    /// global rows are written first and the chart override second.
    /// </para>
    /// </remarks>
    internal ConfigWriteOutcome WriteSettingsForActiveChart(
        IConfigCatalogueWriter writer,
        IReadOnlyDictionary<string, string> values)
    {
        GanttChartRef? chart = _activeChart();
        if (chart is not { } resolved || resolved.Id.IsDefault)
        {
            return writer.WriteSettings(values);
        }

        Dictionary<string, string> global = new(StringComparer.Ordinal);
        Dictionary<string, string?> overrides = new(StringComparer.Ordinal);
        foreach (KeyValuePair<string, string> entry in values)
        {
            if (GanttWorkbookSettings.IsWorkbookGlobal(entry.Key))
            {
                global[entry.Key] = entry.Value;
            }
            else
            {
                overrides[entry.Key] = entry.Value;
            }
        }

        bool wroteGlobal = false;
        if (global.Count > 0)
        {
            ConfigWriteOutcome globalOutcome = writer.WriteSettings(global);
            if (!globalOutcome.Succeeded)
            {
                return globalOutcome;
            }

            wroteGlobal = true;
        }

        return overrides.Count == 0
            ? (wroteGlobal ? ConfigWriteOutcome.Ok() : ConfigWriteOutcome.OkWithoutChanges())
            : writer.WriteChartSettings(resolved.Id, overrides);
    }
}
