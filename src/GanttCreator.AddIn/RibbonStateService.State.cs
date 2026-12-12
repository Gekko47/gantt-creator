using System.Globalization;
using ExcelDna.Integration.CustomUI;
using GanttCreator.Core;
using GanttCreator.Core.Scene;
using GanttCreator.Office;

namespace GanttCreator.AddIn;

internal partial class RibbonStateService
{
    private static string FormatPageCm(double? pt) =>
        pt is { } value
            ? (value / (10.0 * SizePresets.PointsPerMillimetre)).ToString("F2", CultureInfo.InvariantCulture)
            : string.Empty;

    /// <summary>
    /// Gets the plot width the resolver would derive, for the ribbon's
    /// read-only Width display (R5.2). A pure snapshot read.
    /// </summary>
    /// <returns>The plot width in points, or empty when no preset is known.</returns>
    internal virtual string GetPlotWidth() => _state.PlotWidthPt?.ToString("F2", CultureInfo.InvariantCulture) ?? string.Empty;

    /// <summary>
    /// Gets the plot height the resolver would derive, for the ribbon's
    /// read-only Height display (R5.2). A pure snapshot read.
    /// </summary>
    /// <returns>The plot height in points, or empty when no preset is known.</returns>
    internal virtual string GetPlotHeight() => _state.PlotHeightPt?.ToString("F2", CultureInfo.InvariantCulture) ?? string.Empty;

    /// <summary>
    /// One panel measurement's facts: the plot width it produces, the measured row-driven
    /// plot height, and the measured inputs a width change needs to recompute both.
    /// </summary>
    /// <param name="WidthPt">The plot width in points, or null when no measurement is possible.</param>
    /// <param name="HeightPt">The measured live plot height in points, or null when none.</param>
    /// <param name="PanelRightPt">The measured table right edge, in points.</param>
    /// <param name="LeftChromePt">The left chrome the width subtraction uses, in points.</param>
    /// <param name="RightChromePt">The right chrome (margin and outer padding), in points.</param>
    /// <remarks>
    /// The height is the live plot's own height, which is exactly what the owner ruled the
    /// stored <c>SizeHeightCm</c> must mirror: "read live from the plot". It is not a page
    /// dimension and not an export canvas.
    /// </remarks>
    private readonly record struct PlotMeasurement(
        double? WidthPt,
        double? HeightPt,
        double PanelRightPt,
        double LeftChromePt,
        double RightChromePt)
    {
        /// <summary>Gets whether a panel measurement actually succeeded.</summary>
        public bool Measured => PanelRightPt > 0;

        /// <summary>
        /// Gets the smallest composition width that still leaves a readable plot, in points.
        /// </summary>
        public double WorkableMinimumWidthPt =>
            PanelRightPt + LeftChromePt + RightChromePt + PlotGeometryResolver.MinimumPlotWidthPt;
    }

    /// <summary>
    /// Measures the panel once and derives the plot width, the live plot height and the
    /// inputs a width change needs to recompute both without a second host call.
    /// </summary>
    /// <param name="hidden">The hidden set the measurement must honour.</param>
    /// <returns>The measurement; <see cref="PlotMeasurement.Measured"/> is false when none.</returns>
    /// <remarks>
    /// The width uses the SAME subtraction <see cref="PlotGeometryResolver.MeasurePlotWidth"/>
    /// performs, read through that authority so the displayed figure and the rendered plot
    /// cannot drift. The height is the measured body height the resolver's live plot uses.
    /// </remarks>
    private PlotMeasurement MeasurePlot(IReadOnlySet<string> hidden)
    {
        SizePreset? preset = _state.Preset;
        if (preset is null)
        {
            return default;
        }

        IPanelGridMeasurementPort? port = _panelGridMeasurementPort;
        if (port is null)
        {
            return default;
        }

#pragma warning disable CA1031
        try
        {
            // ADR-0078 D4: the boxes describe the active chart, so the measurement of its panel
            // must be that chart's table, not the workbook's first one. With a locator wired and
            // no chart on the active sheet there is no correct target, so the refusal is recorded
            // and the readout keeps its previous value instead of reporting the first chart's
            // panel (plan §15.5 C7).
            if (!TryGetChartTarget(out GanttChartRef? activeChart))
            {
                RecordMeasureRefusal("NoActiveChart");
                return default;
            }

            PanelGridOutcome outcome = port.Measure(MeasuredColumns(hidden), null, activeChart);
            if (!outcome.Succeeded || outcome.Grid is null)
            {
                RecordMeasureRefusal(outcome.Refusal?.ToString() ?? "none");
                return default;
            }

            PanelCellGrid grid = outcome.Grid;
            double marginPt = _state.IsCustomSize
                ? 0
                : GanttPlotMargins.MarginPt(_state.Margin, _state.MarginCm);
            // Same chrome split the Refresh pipeline uses: the plot starts the measured
            // inset inside the anchor column (GanttSheetLayout.LivePlotOriginInsetPt, so
            // its shapes anchor in a visible column), so the R5.2 margin (twice) plus the
            // frame's outer padding rides on the right. Reading the SAME three numbers the
            // factory passes is what keeps the displayed width the width that is rendered.
            double chrome = GanttCatalogues.MetricDefault(_outerPaddingToken);
            double leftChrome = GanttSheetLayout.LivePlotOriginInsetPt;
            double rightChrome = (marginPt * 2) + chrome;
            return new PlotMeasurement(
                PlotGeometryResolver.MeasurePlotWidth(
                    preset,
                    grid.PanelRightPt,
                    leftChromePt: leftChrome,
                    rightChromePt: rightChrome),
                grid.TotalRowHeightPt > 0 ? grid.TotalRowHeightPt : null,
                grid.PanelRightPt,
                leftChrome,
                rightChrome);
        }
        catch (Exception exception)
        {
            RecordMeasureRefusal(exception.GetType().Name);
            return default;
        }
#pragma warning restore CA1031
    }

    /// <summary>
    /// Records one refused panel measurement, with the chart it was taken for.
    /// </summary>
    /// <param name="reason">The typed refusal, or the exception type that replaced it.</param>
    /// <remarks>
    /// A refused measurement is merged into the snapshot as "keep the previous value", so the stale
    /// width it leaves behind is indistinguishable from a fresh one — the owner's "cannot measure the
    /// width" left no trace at all (plan §12.4). One record per refusal is enough to tell a refused
    /// probe from a successful one that happened to return the same number. Never throws: it runs
    /// inside a ribbon callback, and the sink degrades internally.
    /// </remarks>
    private void RecordMeasureRefusal(string reason) =>
        _commandBoundary?.WriteTechnicalRecord(
            string.Create(
                CultureInfo.InvariantCulture,
                $"gantt.ribbon measure refused={reason} chart={ActiveChart()?.Id.Value ?? "none"} columns={MeasuredColumns(_hiddenColumns).Count}"));

    /// <summary>
    /// Applies one measurement to the snapshot, keeping previously known values when this
    /// measurement produced none.
    /// </summary>
    /// <param name="state">The snapshot to update.</param>
    /// <param name="measurement">The measurement to apply.</param>
    /// <returns>The updated snapshot.</returns>
    /// <remarks>
    /// A refusal (no writer, no host, a transient COM failure) reports no height and no
    /// width. Overwriting with null would blank a good readout and forget the height mirror,
    /// so the merge keeps the last known value instead.
    /// </remarks>
    private static RibbonState WithMeasurement(RibbonState state, PlotMeasurement measurement) =>
        state with
        {
            PlotWidthPt = measurement.WidthPt ?? state.PlotWidthPt,
            PlotHeightPt = measurement.HeightPt ?? state.PlotHeightPt,
            SizeHeightCm = measurement.HeightPt is { } heightPt && heightPt > 0
                ? heightPt / (10.0 * SizePresets.PointsPerMillimetre)
                : state.SizeHeightCm,
        };

    /// <summary>
    /// The display names of the visible table columns, in panel order, for one hidden set.
    /// </summary>
    /// <param name="hidden">The user's hidden set; an empty set measures every visible column.</param>
    /// <returns>The columns the live measurement port measures.</returns>
    /// <remarks>
    /// <see cref="GanttColumnVisibility.VisibleColumns"/> is the single authority, so a
    /// hidden column is never measured (R4.8A D5: a hidden column reports width 0 and the
    /// grid refuses it) and an all-hidden set measures nothing (ADR-0065 D4).
    /// </remarks>
    private static List<string> MeasuredColumns(IReadOnlySet<string> hidden) =>
        [.. GanttColumnVisibility.VisibleColumns(hidden)];

    /// <summary>The two plot-date rows, so one invalidation helper serves both ends.</summary>
    private enum PlotDateRow
    {
        /// <summary>The Start row: edit box, calendar button and Auto checkbox.</summary>
        Start,

        /// <summary>The Finish row: edit box, calendar button and Auto checkbox.</summary>
        Finish,
    }

    /// <summary>
    /// Re-invalidates one plot-date row by control id (R5.1a).
    /// </summary>
    /// <param name="row">The row to repaint.</param>
    /// <remarks>
    /// Three targeted invalidations instead of a blanket
    /// <see cref="Invalidate"/>: that call re-queries every getter on the tab to
    /// repaint three controls. The row is invalidated on the accepted path, so
    /// the committed text appears at once, and on every refused path, so a
    /// rejected entry is replaced by the value that was actually kept.
    /// </remarks>
    private void InvalidatePlotDateRow(PlotDateRow row)
    {
        bool start = row == PlotDateRow.Start;
        InvalidateControl(start ? RibbonControlIds.PlotStartDate : RibbonControlIds.PlotFinishDate);
        InvalidateControl(start ? RibbonControlIds.PlotStartCalendar : RibbonControlIds.PlotFinishCalendar);
        InvalidateControl(start ? RibbonControlIds.PlotStartAuto : RibbonControlIds.PlotFinishAuto);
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
    private bool TryPersistPlotRange()
    {
        string startMode = _state.PlotStartAuto ? nameof(PlotRangeMode.DataRange) : nameof(PlotRangeMode.Explicit);
        string finishMode = _state.PlotFinishAuto ? nameof(PlotRangeMode.DataRange) : nameof(PlotRangeMode.Explicit);

        // Validate before persisting so invalid settings never reach the workbook.
        try
        {
            PlotRangeResolver.ValidateSettings(new PlotRangeSettings
            {
                StartMode = startMode,
                FinishMode = finishMode,
                StartDate = _state.PlotStartDate,
                FinishDate = _state.PlotFinishDate,
            });
        }
        catch (ArgumentException exception)
        {
            // A hand-edited workbook can hold Explicit mode with no date. Report
            // it as the row's own warning instead of letting the command
            // boundary translate it into an operation-id error dialog.
            PresentWarning($"{exception.Message} The previous value has been kept.");
            return false;
        }

        return TryWriteSettings(new Dictionary<string, string>(StringComparer.Ordinal)
        {
            ["PlotStartMode"] = startMode,
            ["PlotFinishMode"] = finishMode,
            ["PlotStartDate"] = _state.PlotStartDate,
            ["PlotFinishDate"] = _state.PlotFinishDate,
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
    private bool TryPersistPlotLayout() =>
        TryWriteSettings(new Dictionary<string, string>(StringComparer.Ordinal)
        {
            ["TimeScale"] = _state.TimeScale.ToString(),
            // The month band carries two label forms (MM and MMM), so the
            // format is the user's stored selection rather than a derivation
            // of the scale. The pair is kept compatible by the setter and by
            // the load path (both normalise through
            // GanttChartSettings.IsCompatible), so persisting the selection
            // cannot write a pair the catalogue reader refuses.
            ["PeriodLabelFormat"] = _state.PeriodLabelFormat.ToString(),
            ["Margin"] = _state.Margin.ToString(),
            ["MarginCm"] = _state.MarginCm.ToString("R", CultureInfo.InvariantCulture),
            ["SizePreset"] = _state.Preset?.Key ?? SizePresets.Default.Key,
            ["SizeWidthCm"] = _state.SizeWidthCm.ToString("R", CultureInfo.InvariantCulture),
            ["SizeHeightCm"] = _state.SizeHeightCm.ToString("R", CultureInfo.InvariantCulture),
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
    private bool TryWriteSettings(
        Dictionary<string, string> values,
        string failureMessage = "The plot settings could not be saved.")
    {
        IConfigCatalogueWriter? writer = _catalogueWriter;
        if (writer is null)
        {
            // No workbook wiring (a headless test, or no initialised sheet): the
            // in-memory state is the whole truth and there is nothing to refuse.
            // Record it so a half-armed session is diagnosable instead of
            // silently not persisting and not scheduling a refresh.
            _commandBoundary.WriteTechnicalRecord("gantt.settings persist skipped=no-writer");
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
            _commandBoundary.WriteTechnicalRecord(
                $"gantt.settings persist threw keys={values.Count} type={exception.GetType().FullName}");
            PresentWarning("The plot settings could not be saved. The previous value has been kept.");
            return false;
        }
#pragma warning restore CA1031

        if (outcome.Succeeded)
        {
            ScheduleAutomaticRefresh();
            return true;
        }

        _commandBoundary.WriteTechnicalRecord(
            string.Create(
                CultureInfo.InvariantCulture,
                $"gantt.settings persist refused keys={values.Count} reason={outcome.Refusal}"));
        PresentWarning(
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
    private ConfigWriteOutcome WriteSettingsForActiveChart(
        IConfigCatalogueWriter writer,
        IReadOnlyDictionary<string, string> values)
    {
        GanttChartRef? chart = ActiveChart();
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

    /// <summary>
    /// Opens the theme settings dialog, applies edits through the catalogue
    /// writer, and returns whether themed edits were written. Never throws.
    /// </summary>
    internal bool ShowThemeSettingsDialog()
    {
        if (_catalogueReader is null || _catalogueWriter is null)
        {
            return false;
        }

        // CA1031: the dialog runs on the Excel main STA thread (the Ribbon
        // onAction thread). Any failure must not propagate into Excel.
#pragma warning disable CA1031
        try
        {
            // Read current themed values from the workbook
            ConfigReadOutcome outcome = _catalogueReader.Read();
            if (!outcome.Succeeded)
            {
                return false;
            }

            ThemeEditRequest request = ThemeEditRequestFactory.FromWorkbook(outcome);

            // Show the WinForms dialog. Virtual so tests can substitute a
            // non-blocking dialog result instead of running a message loop.
            //
            // The write is INJECTED into the dialog (R5.6 WI-C) rather than
            // performed here after it closes. The contrast warning has to be
            // shown while the dialog is still open -- a warning the user
            // never sees is not a warning -- and the writer lives in this
            // service, so the dialog calls back through it. The dialog
            // applies the write BEFORE it surfaces the warning, so the
            // warning stays advisory and never blocks the write.
            bool writeRefused = false;
            using ThemeSettingsForm dialog = new ThemeSettingsForm(
                request,
                validated =>
                {
                    ConfigWriteOutcome? writeOutcome = _catalogueWriter.WriteTheme(validated);
                    if (writeOutcome is { Succeeded: true })
                    {
                        ScheduleAutomaticRefresh();
                        return true;
                    }

                    if (writeOutcome is not null)
                    {
                        writeRefused = true;
                        _errorPresenter(
                            $"Failed to write theme settings: {writeOutcome.Refusal}");
                    }

                    return false;
                });
            if (ShowThemeSettingsDialog(dialog) == DialogResult.OK)
            {
                ThemeEditRequest? validated = dialog.GetValidatedRequest();
                if (validated != null)
                {
                    // The dialog already performed the write. A dialog built
                    // without a writer -- which is how the unit tests drive it
                    // -- leaves the write to this method, so the write happens
                    // here in that case and NOT twice.
                    if (dialog.WroteRequest)
                    {
                        return !writeRefused;
                    }

                    ConfigWriteOutcome? writeOutcome = _catalogueWriter.WriteTheme(validated);
                    if (writeOutcome is not null && writeOutcome.Succeeded)
                    {
                        ScheduleAutomaticRefresh();
                        return true;
                    }
                    else if (writeOutcome is not null)
                    {
                        _errorPresenter(
                            $"Failed to write theme settings: {writeOutcome.Refusal}");
                    }
                }
            }
        }
        catch
        {
            // Intentionally empty: a dialog failure must not escape into Excel.
        }
#pragma warning restore CA1031

        return false;
    }

    /// <summary>
    /// Shows the theme settings dialog modally and returns the user's result.
    /// Virtual so tests can substitute a non-blocking dialog result instead of
    /// running a WinForms message loop, which would block forever without a
    /// user to click OK or Cancel.
    /// </summary>
    protected virtual DialogResult ShowThemeSettingsDialog(ThemeSettingsForm dialog) => dialog.ShowDialog();

    /// <summary>
    /// Opens the Page setup form on the requested section and applies one validated
    /// request per OK (R5.27 increment 3). Never throws.
    /// </summary>
    /// <param name="section">The section the form opens on (Size or Margin).</param>
    /// <param name="selectCustom">
    /// Whether the form opens with that section's <c>Custom</c> row selected and its custom
    /// field enabled. The two gallery <c>Custom</c> items pass <see langword="true"/>; the
    /// two split primaries pass <see langword="false"/> so they keep the stored state.
    /// </param>
    /// <returns>Whether the request was applied and persisted.</returns>
    /// <remarks>
    /// Cancel mutates nothing because the dialog never calls the write seam. A refused
    /// write is reported by <see cref="TryWriteSettings"/>' existing sentence, the form
    /// closes, and <see cref="ApplyPageSetup"/> restores the snapshot before the ribbon
    /// repaints. The dialog is modal on the Excel main STA thread; nothing here uses
    /// <c>Task.Run</c> or a sleep.
    /// </remarks>
    internal bool ShowPageSetupDialog(
        PageSetupSection section = PageSetupSection.Size,
        bool selectCustom = false)
    {
        bool writeSucceeded = false;

        // CA1031: the dialog runs on the Excel main STA thread (the Ribbon onAction
        // thread). Any failure must not propagate into Excel.
#pragma warning disable CA1031
        try
        {
            PageSetupRequest request = new(
                _state.Preset?.Key ?? SizePresets.Default.Key,
                GetSizeWidthCm(),
                _state.Margin.ToString(),
                _state.MarginCm);

            using PageSetupForm dialog = new(
                request,
                validated => writeSucceeded = ApplyPageSetup(validated),
                section,
                selectCustom)
            {
                HeightText = GetPageHeightCm(),
            };

            // A dialog built without a writer leaves the write to this method, so the
            // write happens exactly once whichever side owns it (the Theme dialog
            // contract).
            if (ShowPageSetupDialog(dialog) == DialogResult.OK
                && dialog.GetValidatedRequest() is { } validated
                && !dialog.WroteRequest)
            {
                writeSucceeded = ApplyPageSetup(validated);
            }
        }
        catch
        {
            // Intentionally empty: a dialog failure must not escape into Excel.
        }
#pragma warning restore CA1031

        return writeSucceeded;
    }

    /// <summary>
    /// Shows the Page setup dialog modally and returns the user's result.
    /// </summary>
    /// <param name="dialog">The dialog to show.</param>
    /// <returns>The dialog's result.</returns>
    /// <remarks>
    /// Virtual so tests can substitute a non-blocking dialog result instead of running a
    /// WinForms message loop, which would block forever without a user to click OK or
    /// Cancel.
    /// </remarks>
    protected virtual DialogResult ShowPageSetupDialog(PageSetupForm dialog) => dialog.ShowDialog();

    /// <summary>
    /// Applies one validated page-setup request through the single layout write (R5.27
    /// increment 3).
    /// </summary>
    /// <param name="request">The request to validate and apply.</param>
    /// <returns>Whether the request was applied and persisted.</returns>
    /// <remarks>
    /// The sequence is the one every layout setter performs, plus the restore the review
    /// requires: snapshot, validate and build the preset, apply every field, re-measure
    /// once, write once, restore the snapshot on a refusal, then repaint in both
    /// outcomes so the captions and readouts show the stored values. <c>Custom</c> is
    /// constructed from the measured workable-minimum clamp, never looked up through
    /// <see cref="SizePresets.ByKey"/> (which is fixed-only by design).
    /// </remarks>
    internal bool ApplyPageSetup(PageSetupRequest request)
    {
        ArgumentNullException.ThrowIfNull(request);

        if (!PageSetupRequest.TryValidate(request, out PageSetupRequest? normalised, out _)
            || normalised is null)
        {
            return false;
        }

        RibbonState snapshot = _state;

        if (string.Equals(normalised.SizeKey, SizePresets.CustomKey, StringComparison.Ordinal))
        {
            // Custom is marked BEFORE the single measurement so the workable minimum
            // uses the custom-size chrome: a page margin that a custom size ignores
            // must not inflate the minimum (SetSizeWidthCm's rule). The band clamp is
            // applied first so the measurement reads a legal preset, then the measured
            // minimum can raise the width once.
            double bandWidth = CustomSizeCm.ClampWidth(normalised.WidthCm);
            _state = _state with
            {
                Preset = SizePresets.Custom(CustomSizeCm.FromClampedWidth(bandWidth)),
                IsCustomSize = true,
                SizeWidthCm = bandWidth,
            };

            PlotMeasurement measurement = MeasurePlot(_hiddenColumns);
            double minimumCm = measurement.Measured
                ? measurement.WorkableMinimumWidthPt / (10.0 * SizePresets.PointsPerMillimetre)
                : CustomSizeCm.MinimumCm;
            double clampedWidth = Math.Max(
                bandWidth,
                Math.Max(CustomSizeCm.MinimumCm, minimumCm));
            SizePreset clampedPreset =
                SizePresets.Custom(CustomSizeCm.FromClampedWidth(clampedWidth));

            _state = WithMeasurement(
                _state with { Preset = clampedPreset, SizeWidthCm = clampedWidth },
                measurement);
            // The measurement's WidthPt was computed against the band preset; when the
            // measured minimum raised the width, recompute the cached plot width from
            // the final preset exactly as SetSizeWidthCm does.
            _state = WithPlotWidth(
                _state,
                measurement.Measured
                    ? PlotGeometryResolver.MeasurePlotWidth(
                        clampedPreset,
                        measurement.PanelRightPt,
                        measurement.LeftChromePt,
                        measurement.RightChromePt)
                    : null);
        }
        else
        {
            SizePreset? preset = SizePresets.ByKey(normalised.SizeKey);
            if (preset is null)
            {
                return false;
            }

            _ = GanttPlotMargins.TryParse(normalised.MarginKey, out GanttPlotMargin margin);

            // A fixed preset keeps the stored custom-width cache (SetPreset's
            // behaviour); a custom size keeps the stored margin pair because it
            // ignores page margins.
            _state = _state with
            {
                Preset = preset,
                IsCustomSize = false,
                Margin = margin,
                MarginCm = normalised.MarginCm,
            };

            // The fixed-preset path takes its one measurement here, after the preset
            // is committed; the custom path measured its own candidate state above.
            _state = WithMeasurement(_state, MeasurePlot(_hiddenColumns));
        }

        bool persisted = TryPersistPlotLayout();
        if (!persisted)
        {
            _state = snapshot;
        }

        Invalidate();
        return persisted;
    }

    /// <summary>
    /// Opens the chart-title dialog, applies edits through the catalogue
    /// writer, and returns whether title edits were written. Never throws.
    /// </summary>
    internal bool ShowChartTitleDialog()
    {
        if (_catalogueReader is null || _catalogueWriter is null)
        {
            return false;
        }

        // CA1031: the dialog runs on the Excel main STA thread (the Ribbon
        // onAction thread). Any failure must not propagate into Excel.
#pragma warning disable CA1031
        try
        {
            // Read current values from the workbook so the dialog shows the
            // user's actual title, not the code-owned default.
            ConfigReadOutcome outcome = _catalogueReader.Read();
            if (!outcome.Succeeded)
            {
                return false;
            }

            // ADR-0078 D7: the dialog must show the ACTIVE chart's effective title, so a
            // duplicated chart is not pre-filled from the first chart's global row.
            GanttChartRef? activeChart = ActiveChart();
            IReadOnlyDictionary<string, string> settings = activeChart is null
                ? outcome.Settings
                : outcome.SettingsFor(activeChart.Id);
            string currentTitle = settings.TryGetValue("ChartTitle", out string? title)
                ? title
                : GanttCatalogues.SettingDefault("ChartTitle") ?? GanttWorkbookContract.DefaultChartTitle;
            bool currentShow = !settings.TryGetValue("ShowTitle", out string? showText)
                || !string.Equals(showText, "FALSE", StringComparison.Ordinal);

            // Show the WinForms dialog
            using ChartTitleForm dialog = new ChartTitleForm(currentTitle, currentShow);
            if (dialog.ShowDialog() == DialogResult.OK)
            {
                ChartTitleEditRequest? validated = dialog.GetValidatedRequest();
                if (validated != null)
                {
                    // Write exactly the two intended settings rows, to the active chart.
                    ConfigWriteOutcome? writeOutcome = WriteSettingsForActiveChart(
                        _catalogueWriter,
                        ChartTitleEditRequest.ToSettings(validated));
                    if (writeOutcome is not null && writeOutcome.Succeeded)
                    {
                        ScheduleAutomaticRefresh();
                        return true;
                    }
                    else if (writeOutcome is not null)
                    {
                        _errorPresenter(
                            $"Failed to write chart title: {writeOutcome.Refusal}");
                    }
                }
            }
        }
        catch
        {
            // Intentionally empty: a dialog failure must not escape into Excel.
        }
#pragma warning restore CA1031

        return false;
    }

    /// <summary>
    /// Loads the four plot-range settings from the active workbook into the
    /// current state snapshot. Uses the injected IConfigCatalogueReader to read
    /// the settings table. A refused or failed read keeps the in-memory state
    /// untouched (fix for the stuck checkbox: the post-click refresh must not
    /// overwrite a just-set mode with stale snapshot data when the workbook
    /// cannot be read mid-click). A successful read adopts the workbook's
    /// modes and explicit dates, normalising any parseable explicit date
    /// (bare Excel serials from pre-fix workbooks, unpadded input) to
    /// dd-MMM-yy so the edit box never shows a raw number; an unparsable
    /// stored date is kept verbatim so the failure stays visible instead of
    /// being silently replaced. Then derives the effective display dates so
    /// disabled AUTO edit boxes show the current data range date.
    /// Mode text parses through the single PlotRangeModes authority, so the
    /// display and the Refresh pipeline cannot disagree on what AUTO means.
    /// Never throws.
    /// </summary>
    /// <summary>
    /// Adopts the workbook's persisted automatic-refresh switch into the session (R5.20).
    /// </summary>
    /// <param name="settings">The settings map the activation read produced.</param>
    /// <remarks>
    /// The parse belongs to <see cref="GanttAutoRefresh.Parse"/> so an absent or unreadable row
    /// means enabled, exactly as it did before the key existed. This runs only on the two occasions
    /// the workbook is authoritative — first load and a workbook change — because re-seeding on
    /// every Refresh would undo a switch the user had just pressed whose persist Excel refused.
    /// </remarks>
    internal static void SeedPersistedSwitches(IReadOnlyDictionary<string, string> settings)
    {
        ArgumentNullException.ThrowIfNull(settings);

        AutoRefreshPreferences.Shared.ApplyStored(
            settings.TryGetValue(GanttAutoRefresh.SettingKey, out string? stored) ? stored : null);

        // R8.8: the same activation read seeds the PNG-export target and remembered folder.
        PngExportPreferences.Shared.ApplyStored(settings);
    }

    private void LoadPlotSettingsFromWorkbook()
    {
        // R5.26 D4: a refused or skipped read is not evidence that the sheet should be adopted, so
        // the marker is cleared first and set only by a successful read below.
        _activeChartProtectsGanttSheet = null;

        if (_catalogueReader is null)
        {
            return;
        }

        // CA1031: the capture runs inside Ribbon callbacks and Excel events; a
        // source failure keeps the last known snapshot instead of propagating
        // into Excel.
#pragma warning disable CA1031
        try
        {
            ConfigReadOutcome outcome = _catalogueReader.Read();
            if (outcome.Succeeded && outcome.Settings is not null)
            {
                // ADR-0078 D7: the boxes describe the chart on the active sheet, so a per-chart
                // override wins and every other key falls back to the global rows. With no
                // locator, or no active chart, the global map is used exactly as before.
                GanttChartRef? activeChart = ActiveChart();
                IReadOnlyDictionary<string, string> settings = activeChart is null
                    ? outcome.Settings
                    : outcome.SettingsFor(activeChart.Id);

                // R5.26 D4/D10: the one read caches the marker the reconcile consumes. The parse is
                // Core's single ProtectGanttSheet authority, so the refresh path and the open path
                // cannot disagree about what the stored text means.
                _activeChartProtectsGanttSheet = GanttProtectionSwitch.Protects(settings);

                string startMode = settings.TryGetValue("PlotStartMode", out string? startModeVal) ? startModeVal : string.Empty;
                string finishMode = settings.TryGetValue("PlotFinishMode", out string? finishModeVal) ? finishModeVal : string.Empty;
                string startDate = PlotRangeProjection.NormaliseStoredPlotDate(
                    settings.TryGetValue("PlotStartDate", out string? startDateVal) ? startDateVal : string.Empty);
                string finishDate = PlotRangeProjection.NormaliseStoredPlotDate(
                    settings.TryGetValue("PlotFinishDate", out string? finishDateVal) ? finishDateVal : string.Empty);

                bool startAuto = PlotRangeModes.TryParse(startMode, out PlotRangeMode parsedStart)
                    && parsedStart == PlotRangeMode.DataRange;
                bool finishAuto = PlotRangeModes.TryParse(finishMode, out PlotRangeMode parsedFinish)
                    && parsedFinish == PlotRangeMode.DataRange;

                // R5.2 layout settings. Each is parsed through its closed Core
                // authority and falls back to the catalogue default on an
                // absent or unknown stored value, so a workbook that never set
                // a scale renders identically to a freshly initialised one.
                GanttTimeScale timeScale = PlotRangeProjection.ReadTimeScale(settings);
                GanttPlotMargin margin = PlotRangeProjection.ReadMargin(settings);
                double marginCm = PlotRangeProjection.ReadMarginCm(settings);
                SizePreset? preset = PlotRangeProjection.ReadPreset(settings);
                GanttPeriodLabelFormat periodLabelFormat =
                    PlotRangeProjection.ReadPeriodLabelFormat(settings, timeScale);
                double sizeWidthCm = PlotRangeProjection.ReadSizeWidthCm(settings);
                double sizeHeightCm = PlotRangeProjection.ReadSizeHeightCm(settings);

                // The dropdown's ticks and the width display must read the SAME hidden set.
                // This was below the assignment, so PlotWidthPt was measured from the previous
                // activation's set (ADR-0065 D5).
                LoadColumnVisibilityFromWorksheet();

                // R5.25: the duration mode is chart presentation and follows the same
                // overlay as the scale, so a duplicated chart's own value wins and an
                // absent key reads as calendar days.
                GanttDurationMode durationMode = GanttDurationModes.TryParse(
                    settings.TryGetValue(GanttDurationModes.SettingKey, out string? modeText) ? modeText : null,
                    out GanttDurationMode parsedMode)
                    ? parsedMode
                    : GanttDurationModes.Default;

                _state = _state with
                {
                    PlotStartAuto = startAuto,
                    PlotFinishAuto = finishAuto,
                    PlotStartDate = startDate,
                    PlotFinishDate = finishDate,
                    TimeScale = timeScale,
                    PeriodLabelFormat = periodLabelFormat,
                    DurationMode = durationMode,
                    Margin = margin,
                    MarginCm = marginCm,
                    Preset = preset,
                    IsCustomSize = SizePresets.IsCustom(preset),
                    SizeWidthCm = sizeWidthCm,
                    SizeHeightCm = sizeHeightCm,
                };
                // D10/D11: one measurement keeps the live width and height readouts current
                // for presets too — a wider table shrinks the plot inside the same page —
                // and refreshes the SizeHeightCm mirror.
                _state = WithMeasurement(_state, MeasurePlot(_hiddenColumns));

                RefreshEffectivePlotDates(settings);

                // R5.20: the persisted automatic-refresh switch rides the same read on the two
                // occasions the workbook is authoritative (first load, workbook change) and is
                // left alone on every other Refresh. No second catalogue read is spent on it.
                if (_seedPersistedSwitches)
                {
                    SeedPersistedSwitches(settings);
                    _seedPersistedSwitches = false;
                }
            }
        }
        catch
        {
            // Degrade gracefully: the in-memory state is still correct,
            // and the next refresh re-reads the worksheet.
        }
#pragma warning restore CA1031
    }

    /// <summary>
    /// The caller's current day, as an injectable seam.
    /// </summary>
    /// <returns>The host's current date.</returns>
    /// <remarks>
    /// Core never reads a clock, so the ribbon supplies the day the plot-range resolver
    /// anchors its empty-table fallback to. Virtual so a test can pin the default range
    /// instead of depending on the machine's date.
    /// </remarks>
    internal virtual DateOnly Today() => DateOnly.FromDateTime(DateTime.Today);

    /// <summary>
    /// Derives the effective display dates for both edit boxes (fix plan
    /// ruling 1): the explicit date in explicit mode, the TRUE chart plot
    /// bound in automatic mode (the month-snapped extent Refresh renders, not
    /// the raw padded data extent), or empty when neither is known. Uses the
    /// same ingredients Refresh consumes (table rows, row validation, the
    /// plot resolver, then the per-end padding-then-snap), so the disabled
    /// AUTO box shows exactly what Refresh would render. A failed derivation
    /// keeps the last known display value rather than blanking the box.
    /// Never throws.
    /// </summary>
    /// <param name="settings">The effective settings map just loaded from the workbook.</param>
    private void RefreshEffectivePlotDates(IReadOnlyDictionary<string, string> settings)
    {
        (string start, string finish) = PlotRangeProjection.ResolveEffectiveDates(
            _state,
            settings,
            () => ActiveTableReader()?.Read(),
            Today());

        _state = _state with
        {
            EffectivePlotStartDate = start,
            EffectivePlotFinishDate = finish,
        };
    }

    /// <summary>
    /// Arms the service for this session: subscribes the workbook-state events,
    /// loads plot settings from the active workbook, and performs the first
    /// refresh. Called once by <see cref="AddInHost"/> after the host sources
    /// are wired. Never throws.
    /// </summary>
    internal void Activate()
    {
        // Adopt the host's application object, but ONLY when no adapter is
        // present. The application object may be unavailable during
        // AddInHost.AutoOpen (Excel-DNA has not finished initialising) and
        // available by the time the ribbon onLoad or the queued fallback fires;
        // AddInHost therefore injects no adapter in that case, and this re-probe
        // supplies the late-arriving one.
        //
        // An adapter that IS present is authoritative. Re-probing
        // unconditionally used to replace it, which was wrong twice over: on the
        // live path it discarded an adapter the host had deliberately injected,
        // and in a test process running alongside Excel it replaced the test
        // fake with a real adapter over the *developer's open workbook*, making
        // the AddIn suite pass or fail depending on whether Excel happened to be
        // running on the machine.
        if (_applicationAdapter is null)
        {
            object? application = ResolveHostApplication();
            if (application is not null)
            {
                SetApplicationAdapter(new ExcelApplicationAdapter(application));
            }
        }

        // One wiring object per activation: it owns this session's four connections and the
        // scheduler, and replaces any previous set so a second load cannot double-subscribe.
        _eventWiring?.DetachAll();
        _eventWiring = new RibbonEventWiring(
            _applicationAdapter,
            _selectionIdentifier,
            OnSelectionChanged,
            OnSheetActivated,
            OnWorkbookStateChanged,
            OnWorkbookActivated);
        _eventWiring.Subscribe();
        LoadPlotSettingsFromWorkbook();

        // Deliberately NO outline-symbol repair here. Activate runs on every add-in load,
        // including in the AddIn test host, where ExcelDnaUtil.Application resolves the
        // developer's LIVE Excel; a repair call from here reached that instance and wrote
        // a `gantt.protection protect outlining` record into the AutoOpen fixtures,
        // turning 9 AddInHostTests red. The reopen case is covered where it is safe: the
        // workbook-state handler repairs before its refresh (3ef5507), and a chart refresh
        // re-applies the option through the protect cycle (5a44c4d).
        Refresh();

        // R5.26 D3/D5: a cold start may load into an already-open workbook, where the activation
        // event was delivered before this subscription existed. The reconciler is injected, so this
        // is inert until the host wires the live one and a test can never touch live Excel.
        ReconcileProtection();
    }

    /// <summary>
    /// Resolves the live Excel application object for
    /// <see cref="Activate"/>'s late re-probe. A seam, not a direct call,
    /// because <c>ExcelDnaUtil.Application</c> resolves the *running* Excel
    /// instance even from a process that never loaded the add-in: a test that
    /// asserted on the production probe's result would silently depend on
    /// whether Excel was open on the machine.
    /// </summary>
    /// <returns>The live application object, or null when the host supplied none.</returns>
    internal virtual object? ResolveHostApplication() => ExcelDna.Integration.ExcelDnaUtil.Application;

    /// <summary>
    /// Whether **Undo paste** has anything to undo on the chart the user is looking at.
    /// </summary>
    /// <remarks>
    /// The active chart is read here, not in the session, so a sheet switch re-evaluates the answer
    /// on the invalidation <see cref="Refresh"/> already performs: a chart with nothing armed
    /// disables the button instead of leaving it live until the command refuses.
    /// </remarks>
    /// <returns><see langword="true"/> when the armed ids belong to the active chart.</returns>
    internal bool IsPasteUndoAvailable() => PasteUndoSession.Current.IsAvailableFor(ActiveChart());

    /// <summary>
    /// Captures a fresh snapshot from the injected sources and invalidates the Ribbon.
    /// </summary>
    /// <param name="reloadSettings">
    /// Whether to re-read the workbook's plot settings first. The activation handler passes
    /// <see langword="false"/> after its own read (R5.26 D4/D9), so one activation spends one read.
    /// Every pre-existing caller keeps the re-reading behaviour.
    /// </param>
    internal void Refresh(bool reloadSettings = true)
    {
        if (reloadSettings)
        {
            LoadPlotSettingsFromWorkbook();
        }

        _state = CaptureSnapshot(_state, ReadSnapshotFacts());

        // Re-measure on every refresh so the plot width and height displays are the live
        // numbers whatever the size mode is (R8.9 D10). A refusal keeps the previous value.
        _state = WithMeasurement(_state, MeasurePlot(_hiddenColumns));

        Invalidate();

        // Owner ruling D-4: every chart refresh restores the add-in tab, so a
        // refresh cannot leave the user looking at the Table Design tab.
        ActivateGanttTab();
    }

    /// <summary>
    /// Republishes the snapshot after a table change, without reloading the plot settings
    /// and without re-deriving the plot range. Never throws.
    /// </summary>
    /// <param name="plotStart">
    /// The inclusive plot start the pass rendered, or null when unknown or when the
    /// projection is not driven by a pass.
    /// </param>
    /// <param name="plotFinish">
    /// The inclusive plot finish the pass rendered, or null when unknown or when the
    /// projection is not driven by a pass.
    /// </param>
    /// <param name="measurePlot">
    /// Whether to re-read the hidden-column set and re-measure the plot. The explicit
    /// Refresh did both through <see cref="Refresh"/> and keeps them; the automatic and
    /// suspended paths never did.
    /// </param>
    /// <remarks>
    /// <para>
    /// <b>This is the ribbon's projection of the table, not of the render.</b> The
    /// scheduled pass and the scheduler's suspended path both call it, so the cell-aware
    /// controls follow the sheet whether or not a chart is rebuilt (owner ruling
    /// 2026-11-27).
    /// </para>
    /// <para>
    /// <b>No plot-settings reload.</b> <see cref="LoadPlotSettingsFromWorkbook"/> re-derives
    /// the AUTO dates from its own table read, which is the second derivation the refresh
    /// outcome's plot fields exist to prevent; the caller supplies the range the pass
    /// actually used.
    /// </para>
    /// </remarks>
    internal void RefreshAfterTableChange(
        DateOnly? plotStart = null,
        DateOnly? plotFinish = null,
        bool measurePlot = false)
    {
        _state = CaptureSnapshot(_state, ReadSnapshotFacts());

        if (measurePlot)
        {
            // The explicit Refresh re-asks the sheet the same two questions the full
            // Refresh asks, so a manually unhidden managed column and a live geometry
            // change are both reflected. The automatic and suspended paths never measured.
            LoadColumnVisibilityFromWorksheet();
            _state = WithMeasurement(_state, MeasurePlot(_hiddenColumns));
        }

        UpdateEffectivePlotDates(plotStart, plotFinish);
        Invalidate();
    }

    /// <summary>
    /// Reads the workbook facts one snapshot needs and refreshes the cached rows the
    /// row-action context reads. Never throws.
    /// </summary>
    /// <returns>
    /// The freshly probed facts. A failed read leaves every fact null, which keeps the
    /// published value (the sticky-snapshot policy).
    /// </returns>
    private SnapshotProbeFacts ReadSnapshotFacts()
    {
        // Probe the workbook facts the mode and the data-gated controls need (R5.16).
        // Succeeded is the sheet-initialised fact: the previous `refusal != TableMissing`
        // test counted a workbook-less host as initialised. ConfigurationPresent
        // separates a first run from a damaged workbook that needs repair. Every value
        // stays nullable so a transient probe failure keeps the last known values instead
        // of flipping the ribbon to FirstRun.
        bool? sheetInitialised = null;
        bool? configurationPresent = null;
        bool? ganttSheetPresent = null;
        bool? criticalIntervalParentAvailable = null;
        bool? activeSheetIsGanttSheet = null;
        bool? hasGroups = null;
        if (ActiveTableReader() is { } activeReader)
        {
#pragma warning disable CA1031
            try
            {
                GanttTableReadOutcome tableOutcome = activeReader.Read();
                sheetInitialised = tableOutcome.Succeeded;
                configurationPresent = tableOutcome.ConfigurationPresent;
                ganttSheetPresent = tableOutcome.GanttSheetPresent;
                activeSheetIsGanttSheet = tableOutcome.ActiveSheetIsGanttSheet;
                criticalIntervalParentAvailable =
                    tableOutcome.Succeeded && RibbonSnapshotFactory.HasEligibleParent(tableOutcome.Rows);
                if (tableOutcome.Succeeded)
                {
                    _lastTableRows = tableOutcome.Rows;
                    hasGroups = tableOutcome.Rows.Any(row => !string.IsNullOrEmpty(row.ParentId));
                }
            }
            catch
            {
                // Keep the previous values: a transient COM failure must
                // not grey the controls (same policy as the source probes).
            }
#pragma warning restore CA1031
        }

        // Plan §16.10 C7b: the locator owns "is the active sheet a chart sheet", so the read no
        // longer has to answer it. In a live session the locator is always wired, and a locator that
        // names no chart is exactly the user sitting on a sheet that carries none — which is why the
        // read alone cannot be trusted for this gate once the add-in is active.
        if (ProbeActiveSheetIsGanttSheet() is { } fromLocator)
        {
            activeSheetIsGanttSheet = fromLocator;
        }

        return new SnapshotProbeFacts(
            SheetInitialised: sheetInitialised,
            ConfigurationPresent: configurationPresent,
            GanttSheetPresent: ganttSheetPresent,
            CriticalIntervalParentAvailable: criticalIntervalParentAvailable,
            ActiveSheetIsGanttSheet: activeSheetIsGanttSheet,
            HasGroups: hasGroups);
    }

    /// <summary>
    /// Answers "is the active sheet a Gantt chart sheet" from the locator, which owns that question.
    /// </summary>
    /// <returns>
    /// <see langword="true"/> or <see langword="false"/> when a locator is wired, or
    /// <see langword="null"/> when none is, so a session without one keeps the read's answer.
    /// </returns>
    /// <remarks>
    /// Written as its own probe rather than reusing <see cref="ActiveChart"/> so the two callers read
    /// differently: this one asks a yes/no question and treats a locator failure as "not
    /// determinable" (the sticky policy keeps the published value) rather than as "no chart".
    /// </remarks>
    private bool? ProbeActiveSheetIsGanttSheet()
    {
        if (_chartLocator is null)
        {
            return null;
        }

        // CA1031: a locator failure is a host failure, and the probe is nullable precisely so it
        // can report "not determinable" instead of flipping the gate.
#pragma warning disable CA1031
        try
        {
            return _chartLocator.FindActiveChart() is not null;
        }
        catch
        {
            return null;
        }
#pragma warning restore CA1031
    }

    /// <summary>
    /// Refreshes the ribbon after a plot control commit WITHOUT re-reading
    /// the workbook. Retained for contract tests; the setters now invalidate
    /// directly, so the click path no longer calls this. Never throws.
    /// </summary>
    internal void RefreshAfterPlotClick()
    {
        // CA1031: runs inside Ribbon callbacks; any failure degrades to the
        // last known snapshot rather than propagating into Excel.
#pragma warning disable CA1031
        try
        {
            _state = CaptureSnapshot(
                _state,
                new SnapshotProbeFacts(SheetInitialised: _state.SheetInitialised));
            _state = WithMeasurement(_state, MeasurePlot(_hiddenColumns));
            Invalidate();
        }
        catch
        {
            // Degrade gracefully: the in-memory state is still correct.
        }
#pragma warning restore CA1031
    }

    /// <summary>
    /// Gets whether the control with <paramref name="controlId"/> is enabled. Every control is a pure
    /// read of the cached snapshot: no Excel probe, no ribbon call, no log write, and no exception for
    /// any input. Never throws.
    /// </summary>
    /// <param name="controlId">The Ribbon control ID, or null when unprobeable.</param>
    /// <returns>The control's enabled state (fail-open for unknown IDs).</returns>
    /// <remarks>
    /// The two protection toggles are answered here rather than from <see cref="RibbonState"/>'s
    /// snapshot table because their enablement is a ribbon fact rather than a document fact: both are
    /// always available on an initialised sheet, and what varies is the state they report. Asking a
    /// lock button to be "enabled only when there is something to unlock" is what made the previous
    /// shape pair unable to enable itself.
    /// </remarks>
    internal virtual bool GetEnabled(string? controlId) => controlId switch
    {
        // Owner ruling 2026-11-09: the two toggles replace the shape pair. A toggle is always
        // available on an initialised sheet — what varies is the state it reports, not whether it
        // can be pressed. R5.16b adds the active-sheet gate like every other chart command.
        RibbonControlIds.ToggleChartLock
            or RibbonControlIds.ToggleCellLock
            or RibbonControlIds.ToggleAutoRefresh =>
            _state.HasActiveWorkbook && _state.SheetInitialised && _state.ActiveSheetIsGanttSheet,
        _ => _state.IsEnabled(controlId),
    };

    /// <summary>
    /// Records that a refresh completed (R8.8), so the next Export PNG click knows the
    /// chart on the sheet matches the table. Store-only: nothing queries this during a
    /// ribbon refresh, so it costs no invalidation. Marks the active chart (CR01).
    /// </summary>
    internal void MarkChartRenderCurrent() => MarkChartRenderCurrent(ActiveChart());

    /// <summary>Records that a refresh completed for the pass's chart (CR01).</summary>
    internal void MarkChartRenderCurrent(GanttChartRef? chart) =>
        FactsFor(chart, create: true)!.RenderCurrent = true;

    /// <summary>Whether this composition can resolve an active chart (CR01 publish-time proof).</summary>
    internal bool HasChartLocator => _chartLocator is not null;

    /// <summary>
    /// Whether the named chart still exists, by identity, in the active workbook
    /// (CR01 proof point 3, ARCHITECTURE §1.3): the origin chart need not be the
    /// active chart — same-workbook navigation to another chart still proves
    /// existence — but a chart absent from the active workbook never proves.
    /// A locator failure is unprovable and returns <see langword="false"/>, the
    /// safe direction.
    /// </summary>
    /// <param name="chart">The captured chart whose existence is being proven.</param>
    /// <returns><see langword="true"/> only when a chart with the same identity is enumerated.</returns>
    internal bool ChartExistsInActiveWorkbook(GanttChartRef chart)
    {
#pragma warning disable CA1031 // A locator failure leaves the chart unproven, which drops the publish.
        try
        {
            IReadOnlyList<GanttChartRef>? charts = _chartLocator?.FindAllCharts();
            return charts is not null && charts.Any(candidate => candidate.Id.Equals(chart.Id));
        }
        catch
        {
            return false;
        }
#pragma warning restore CA1031
    }

    /// <summary>
    /// Publishes the primitive identifiers of the last accepted scene (R9.4).
    /// </summary>
    /// <param name="ids">
    /// The accepted scene's identifiers in scene order, or <see langword="null"/> to clear them.
    /// </param>
    /// <remarks>
    /// Called by the refresh postlude after <see cref="MarkChartRenderCurrent()"/>, so a current
    /// render always carries its identifier set. The set is cleared wherever
    /// <see cref="ChartRenderCurrent"/> is cleared, which is what keeps the invariant
    /// "render current implies identifiers present" true across a workbook change. The list is
    /// copied into an ordinal set so a later mutation of the caller's list cannot change a proof.
    /// </remarks>
    internal void SetCurrentScenePrimitiveIds(IReadOnlyList<string>? ids) =>
        SetCurrentScenePrimitiveIds(ids, ActiveChart());

    /// <summary>Publishes the accepted scene's identifiers for the pass's chart (CR01).</summary>
    internal void SetCurrentScenePrimitiveIds(IReadOnlyList<string>? ids, GanttChartRef? chart)
    {
        FactsFor(chart, create: true)!.SceneIds = ids is null
            ? null
            : new HashSet<string>(ids, StringComparer.Ordinal);
    }

    /// <summary>
    /// Retrieves the last accepted scene's primitive identifier set (R9.4).
    /// </summary>
    /// <param name="ids">The published set when one exists, otherwise an empty set.</param>
    /// <returns>
    /// <see langword="true"/> when a set was published; <see langword="false"/> when no render has
    /// been accepted for this workbook, in which case the duplicate proof must defer.
    /// </returns>
    internal bool TryGetCurrentScenePrimitiveIds(out IReadOnlySet<string> ids) =>
        TryGetCurrentScenePrimitiveIds(ActiveChart(), out ids);

    /// <summary>Retrieves the named chart's accepted scene identifiers (CR01): a chart with no
    /// accepted render in this generation defers, never borrowing another chart's set.</summary>
    internal bool TryGetCurrentScenePrimitiveIds(GanttChartRef? chart, out IReadOnlySet<string> ids)
    {
        if (FactsFor(chart, create: false)?.SceneIds is { } current)
        {
            ids = current;
            return true;
        }

        ids = _noScenePrimitiveIds;
        return false;
    }

    private static readonly IReadOnlySet<string> _noScenePrimitiveIds =
        new HashSet<string>(StringComparer.Ordinal);

    /// <summary>
    /// Selects the PNG-export target from the pressed menu toggle (R8.8), persists it in the
    /// workbook, and re-queries the two toggles and the main button's label.
    /// </summary>
    /// <param name="controlId">The toggle's control id, or null when unprobeable.</param>
    /// <remarks>
    /// A toggled-off press still selects its own target, so the pair behaves as radio buttons:
    /// clicking the active row never leaves both rows unpressed. A refused persist leaves the
    /// session choice standing; the workbook row is re-written on the next change.
    /// </remarks>
    internal void SetPngExportTarget(string? controlId)
    {
        PngExportTarget target =
            string.Equals(controlId, RibbonControlIds.ExportPngTargetFile, StringComparison.Ordinal)
                ? PngExportTarget.File
                : PngExportTarget.Clipboard;
        PngExportPreferences.Shared.Target = target;

        _ = _catalogueWriter?.WriteSettings(new Dictionary<string, string>(StringComparer.Ordinal)
        {
            [GanttPngExport.TargetSettingKey] = GanttPngExport.Format(target),
        });

        InvalidateControl(RibbonControlIds.ExportPng);
        InvalidateControl(RibbonControlIds.ExportPngTargetClipboard);
        InvalidateControl(RibbonControlIds.ExportPngTargetFile);
    }

    /// <summary>
    /// Records the folder a successful file export wrote to (R8.8 D9): the session snapshot and
    /// the workbook row, so the next save dialog reopens there.
    /// </summary>
    /// <param name="folder">The chosen folder, or null/blank to record nothing.</param>
    internal void PersistPngExportFolder(string? folder)
    {
        if (string.IsNullOrWhiteSpace(folder))
        {
            return;
        }

        PngExportPreferences.Shared.Folder = folder;
        _ = _catalogueWriter?.WriteSettings(new Dictionary<string, string>(StringComparer.Ordinal)
        {
            [GanttPngExport.FolderSettingKey] = folder,
        });
    }

    /// <summary>
    /// Resolves the save dialog's initial folder (R8.8 D9): the remembered folder when it still
    /// exists, else the active workbook's own folder, else null for the host default.
    /// </summary>
    /// <returns>The initial directory, or null.</returns>
    internal string? ResolvePngExportInitialFolder()
    {
        string remembered = PngExportPreferences.Shared.Folder;
        return !string.IsNullOrWhiteSpace(remembered) && Directory.Exists(remembered)
            ? remembered
            : _applicationAdapter?.ActiveWorkbookFolder();
    }

    /// <summary>
    /// Gets whether the Ribbon group with <paramref name="groupId"/> is visible
    /// (R5.16). A pure read of the cached snapshot: no Excel probe, no ribbon
    /// call, and no exception for any input. Never throws.
    /// </summary>
    /// <param name="groupId">The Ribbon group ID, or null when unprobeable.</param>
    /// <returns>The group's visibility (fail-closed: an unknown ID is hidden).</returns>
    internal virtual bool GetVisible(string? groupId) => _state.IsVisible(groupId);

    /// <summary>
    /// Gets whether the CHART toggle is pressed, which is the state the button shows.
    /// </summary>
    /// <param name="control">The Ribbon control, or <see langword="null"/>.</param>
    /// <returns><see langword="true"/> while the chart's shapes are locked.</returns>
    /// <remarks>
    /// Pressed means locked, which is the conventional reading of a toggle and needs no legend. The
    /// value comes from <see cref="ProtectionPreferences"/>, the same object the protection port reads,
    /// so the button cannot disagree with what the sheet actually enforces.
    /// </remarks>
    internal static bool GetToggleChartLockPressed(IRibbonControl? control)
    {
        _ = control;
        return ProtectionPreferences.Shared.ChartLocked;
    }

    /// <summary>
    /// Gets whether the CELL toggle is pressed: <see langword="true"/> while the cells outside the
    /// visible table are read-only.
    /// </summary>
    /// <param name="control">The Ribbon control, or <see langword="null"/>.</param>
    /// <returns><see langword="true"/> while those cells are locked, which is the default.</returns>
    internal static bool GetToggleCellLockPressed(IRibbonControl? control)
    {
        _ = control;
        return !ProtectionPreferences.Shared.CellsUnlocked;
    }

    /// <summary>
    /// The wording the CHART toggle shows for a lock state (R5.18f, owner ruling 2026-11-13).
    /// </summary>
    /// <param name="locked">Whether the chart's shapes are locked.</param>
    /// <returns>The control's label.</returns>
    /// <remarks>
    /// The label states the <em>current state</em> rather than an action, because the control is a
    /// toggle whose pressed state already says what is true; an action label ("Lock chart" while
    /// unlocked) would contradict it. It is a separate function so the wording has one authority and
    /// can be pinned without a host.
    /// </remarks>
    internal static string ChartLockLabel(bool locked) => locked ? "Chart locked" : "Chart unlocked";

    /// <summary>
    /// The wording the CELL toggle shows for a lock state (R5.18f), the parallel of
    /// <see cref="ChartLockLabel"/>.
    /// </summary>
    /// <param name="locked">Whether the cells outside the visible table are locked.</param>
    /// <returns>The control's label.</returns>
    internal static string CellLockLabel(bool locked) => locked ? "Cells locked" : "Cells unlocked";

    /// <summary>The three add-entity split buttons, in ribbon order (R5.18g).</summary>
    /// <remarks>
    /// A family is a menu, not an entity kind: the Add activity menu mixes activities, a
    /// delay event and procurement rows because that is how a user thinks about them, while
    /// <see cref="GanttEntityType"/> describes how they render. The mapping below is the menu
    /// structure, and a test asserts every menu item the XML declares belongs to a family.
    /// </remarks>
    internal enum AddEntityFamily
    {
        /// <summary>The Add activity split button.</summary>
        Activity = 0,

        /// <summary>The Add milestone split button.</summary>
        Milestone = 1,

        /// <summary>The Add elements split button.</summary>
        Element = 2,
    }

    /// <summary>The add-entity split buttons' remembered picks and mappings.</summary>
    private readonly EntityAddMenuModel _addMenu;

    /// <summary>The family a type's menu belongs to, or <see langword="null"/> when no menu offers it.</summary>
    /// <param name="type">The entity type.</param>
    /// <returns>The family, or null for a type the ribbon cannot add from a split button.</returns>
    internal static AddEntityFamily? FamilyOf(GanttEntityType type) => EntityAddMenuModel.FamilyOf(type);

    /// <summary>The family's default type, which is what its primary adds before any pick.</summary>
    /// <param name="family">The split-button family.</param>
    /// <returns>The default entity type.</returns>
    internal static GanttEntityType DefaultTypeFor(AddEntityFamily family) =>
        EntityAddMenuModel.DefaultTypeFor(family);

    /// <summary>
    /// The type the family's primary button will add: the last menu pick, or the family
    /// default when that pick is not currently permitted.
    /// </summary>
    /// <param name="family">The split-button family.</param>
    /// <returns>The entity type the primary action would add right now.</returns>
    /// <remarks>
    /// The fallback is what keeps the primary usable. A Critical Interval is offered only when
    /// a row can own one; if the user picked it while it was available and later removed the
    /// last eligible parent, the primary must not stay pointed at an action the menu itself
    /// now disables. The permission question is asked through the same <c>getEnabled</c>
    /// truth table the menu item uses, so the two cannot disagree.
    /// </remarks>
    internal GanttEntityType PrimaryTypeFor(AddEntityFamily family) => _addMenu.PrimaryTypeFor(family);

    /// <summary>Records a menu pick so that family's primary follows it.</summary>
    /// <param name="type">The type the menu action just added.</param>
    /// <remarks>
    /// Recording happens on the way to the command, not on success: the user's choice is what
    /// the primary should remember, and a refused add is still a choice they made. The
    /// family's primary label is invalidated so Excel asks for it again.
    /// </remarks>
    internal void RememberAddedType(GanttEntityType type)
    {
        if (_addMenu.Remember(type) is { } family)
        {
            InvalidateControl(EntityAddMenuModel.PrimaryControlIdFor(family));
        }
    }

    /// <summary>The ribbon id of a family's primary button.</summary>
    /// <param name="family">The split-button family.</param>
    /// <returns>The control id.</returns>
    internal static string PrimaryControlIdFor(AddEntityFamily family) =>
        EntityAddMenuModel.PrimaryControlIdFor(family);

    /// <summary>The family a primary button id belongs to, or <see langword="null"/>.</summary>
    /// <param name="controlId">The control id.</param>
    /// <returns>The family, or null when the id is not one of the three primaries.</returns>
    internal static AddEntityFamily? FamilyOfPrimary(string? controlId) =>
        EntityAddMenuModel.FamilyOfPrimary(controlId);

    /// <summary>
    /// The visible label for an add-entity split button's primary, projected from the
    /// catalogue so no display name is authored twice.
    /// </summary>
    /// <param name="controlId">The primary's control id.</param>
    /// <param name="state">The state service holding the remembered choice.</param>
    /// <returns>The catalogue display name, or an empty string for an unknown id.</returns>
    internal static string AddEntityPrimaryLabel(string? controlId, RibbonStateService state)
    {
        ArgumentNullException.ThrowIfNull(state);
        return FamilyOfPrimary(controlId) is { } family
            ? EntityTypeCatalog.Format(state.PrimaryTypeFor(family))
            : string.Empty;
    }

    internal static string AddEntityPrimaryGlyph(GanttEntityType type) =>
        EntityAddMenuModel.AddEntityPrimaryGlyph(type);

    /// <summary>
    /// The picture for an add-entity primary, read from the same remembered choice the
    /// label reads.
    /// </summary>
    /// <param name="controlId">The primary's control id.</param>
    /// <param name="state">The state service holding the remembered choice.</param>
    /// <returns>The picture, or null when the id is not one of the three primaries.</returns>
    internal static object? AddEntityPrimaryImage(string? controlId, RibbonStateService state)
    {
        ArgumentNullException.ThrowIfNull(state);
        return FamilyOfPrimary(controlId) is { } family
            ? RibbonGlyphAssets.ForState(AddEntityPrimaryGlyph(state.PrimaryTypeFor(family)), 32)
            : null;
    }

    /// <summary>
    /// Gets the CHART toggle's current label, read from the same preference object the protection
    /// port uses, so the wording cannot disagree with what the sheet enforces.
    /// </summary>
    /// <param name="control">The Ribbon control, or <see langword="null"/>.</param>
    /// <returns>The label for the current state.</returns>
    internal static string GetToggleChartLockLabel(IRibbonControl? control)
    {
        _ = control;
        return ChartLockLabel(ProtectionPreferences.Shared.ChartLocked);
    }

    /// <summary>
    /// Gets the CELL toggle's current label, the parallel of <see cref="GetToggleChartLockLabel"/>.
    /// </summary>
    /// <param name="control">The Ribbon control, or <see langword="null"/>.</param>
    /// <returns>The label for the current state.</returns>
    internal static string GetToggleCellLockLabel(IRibbonControl? control)
    {
        _ = control;
        return CellLockLabel(!ProtectionPreferences.Shared.CellsUnlocked);
    }

    /// <summary>
    /// Gets the CHART toggle's picture for the current state (D1, D7): the closed padlock while
    /// the chart is locked, the open one while it is released.
    /// </summary>
    /// <param name="control">The Ribbon control, or <see langword="null"/>.</param>
    /// <returns>The <c>IPictureDisp</c> the host displays, or null when the asset is missing.</returns>
    /// <remarks>
    /// Read from the same <see cref="ProtectionPreferences"/> the label and the protection port
    /// read, so the glyph, the wording and what the sheet enforces cannot disagree.
    /// </remarks>
    internal static object? GetToggleChartLockImage(IRibbonControl? control)
    {
        _ = control;
        return RibbonGlyphAssets.ForState(
            ProtectionPreferences.Shared.ChartLocked
                ? RibbonGlyphCatalog.ChartLockClosed
                : RibbonGlyphCatalog.ChartLockOpen,
            16);
    }

    /// <summary>
    /// Gets the CELL toggle's picture for the current state; the parallel of
    /// <see cref="GetToggleChartLockImage"/>.
    /// </summary>
    /// <param name="control">The Ribbon control, or <see langword="null"/>.</param>
    /// <returns>The <see cref="object"/> the host displays, or null when the asset is missing.</returns>
    internal static object? GetToggleCellLockImage(IRibbonControl? control)
    {
        _ = control;
        return RibbonGlyphAssets.ForState(
            ProtectionPreferences.Shared.CellsUnlocked
                ? RibbonGlyphCatalog.CellLockOpen
                : RibbonGlyphCatalog.CellLockClosed,
            16);
    }

    /// <summary>
    /// Gets whether the automatic-refresh toggle is pressed, which is the switch's state (R5.20).
    /// </summary>
    /// <param name="control">The Ribbon control, or <see langword="null"/>.</param>
    /// <returns><see langword="true"/> while the automatic refresh is enabled.</returns>
    /// <remarks>
    /// Pressed means enabled, which is the conventional reading of a toggle and matches the lock
    /// toggles beside it. The value comes from <see cref="AutoRefreshPreferences"/>, the same object
    /// <see cref="GanttRefreshScheduler"/> reads, so the button cannot disagree with the pipeline.
    /// </remarks>
    internal static bool GetToggleAutoRefreshPressed(IRibbonControl? control)
    {
        _ = control;
        return AutoRefreshPreferences.Shared.AutoRefreshEnabled;
    }

    /// <summary>
    /// The wording the automatic-refresh toggle shows for a state (R5.20), the parallel of
    /// <see cref="ChartLockLabel"/>.
    /// </summary>
    /// <param name="enabled">Whether the automatic refresh is enabled.</param>
    /// <returns>The control's label.</returns>
    /// <remarks>
    /// The label states the current state rather than an action, because the pressed state already
    /// says what is true. A separate function keeps the wording in one place and pins it without a
    /// host.
    /// </remarks>
    internal static string AutoRefreshLabel(bool enabled) => enabled ? "Auto refresh on" : "Auto refresh off";

    /// <summary>
    /// Gets the automatic-refresh toggle's current label (R5.20).
    /// </summary>
    /// <param name="control">The Ribbon control, or <see langword="null"/>.</param>
    /// <returns>The label for the current state.</returns>
    internal static string GetToggleAutoRefreshLabel(IRibbonControl? control)
    {
        _ = control;
        return AutoRefreshLabel(AutoRefreshPreferences.Shared.AutoRefreshEnabled);
    }

    /// <summary>Gets whether the clipboard is the selected PNG-export target (R8.8).</summary>
    /// <param name="control">The ribbon control, or null when unavailable.</param>
    /// <returns><see langword="true"/> when the main export action copies to the clipboard.</returns>
    internal static bool GetExportPngClipboardPressed(IRibbonControl? control)
    {
        _ = control;
        return PngExportPreferences.Shared.Target == PngExportTarget.Clipboard;
    }

    /// <summary>Gets whether the verified file write is the selected PNG-export target (R8.8).</summary>
    /// <param name="control">The ribbon control, or null when unavailable.</param>
    /// <returns><see langword="true"/> when the main export action writes a file.</returns>
    internal static bool GetExportPngFilePressed(IRibbonControl? control)
    {
        _ = control;
        return PngExportPreferences.Shared.Target == PngExportTarget.File;
    }

    /// <summary>Gets the Export PNG main button's label, which names its current target (R8.8).</summary>
    /// <param name="control">The ribbon control, or null when unavailable.</param>
    /// <returns>The target-specific label, so the main action's ability is visible.</returns>
    internal static string GetExportPngLabel(IRibbonControl? control)
    {
        _ = control;
        return PngExportPreferences.Shared.Target == PngExportTarget.File
            ? "Export PNG to file"
            : "Export PNG to clipboard";
    }

    /// <summary>
    /// Returns how many items the description-label dropdown offers: the row's
    /// projected positions plus the leading <c>Default</c> item that clears the
    /// cell (R5.5 ruling 5 â€” blank resolves to the style default / Auto
    /// cascade, Â§22). A pure read of the cached snapshot. Never throws.
    /// </summary>
    internal int GetDescriptionLabelCount() => RibbonDropdownProjection.GetDescriptionLabelCount(_state);

    /// <summary>
    /// Returns the label for one column menu row, stating that column's CURRENT
    /// visibility: <c>Type (shown)</c> or <c>Type (hidden)</c>.
    /// </summary>
    /// <param name="itemId">The menu row's id, <c>col</c> + the column display name.</param>
    /// <returns>The row label, or an empty string when the id names no offered column.</returns>
    /// <remarks>
    /// The label says which state it is in rather than naming an action, so it cannot
    /// contradict the tick beside it. It is also the channel a screen reader reads: a
    /// tick is silent, so the two state the same fact.
    /// </remarks>
    internal string GetColumnVisibilityLabel(string? itemId) =>
        !TryParseColumnItemId(itemId, out string? name)
            ? string.Empty
            : _hiddenColumns.Contains(name) ? name + " (hidden)" : name + " (shown)";

    /// <summary>
    /// Returns the image for one column menu row (R5.18h): the tick when that column is
    /// shown, the dash when it is hidden.
    /// </summary>
    /// <param name="itemId">The menu row's id, <c>col</c> + the column display name.</param>
    /// <returns>The row's picture, or null when the id names no offered column or the
    /// glyph is unavailable.</returns>
    /// <remarks>
    /// The 16 px pair is served: a menu row is a normal-height row, so a 32 px picture
    /// would set the row height itself — the taller rows the owner reported.
    /// </remarks>
    internal object? GetColumnVisibilityImage(string? itemId) =>
        TryParseColumnItemId(itemId, out string? name)
            ? RibbonGlyphAssets.ForState(
                _hiddenColumns.Contains(name)
                    ? RibbonGlyphCatalog.ColumnHidden
                    : RibbonGlyphCatalog.ColumnVisible,
                16)
            : null;

    /// <summary>
    /// Applies the automatic-refresh switch from the ribbon: records it, discards any pass already
    /// inside its debounce window, and persists it to the workbook (R5.20).
    /// </summary>
    /// <param name="enabled">The state the toggle has moved to.</param>
    /// <remarks>
    /// <para>
    /// <b>The requested state is assigned, never flipped</b>, so a duplicate or re-entrant callback
    /// cannot invert the user's intent — the same rule the lock toggles follow.
    /// </para>
    /// <para>
    /// <b>Switching off cancels the pending pass.</b> A pass queued before the click would render
    /// after it, which is exactly the surprise the switch exists to remove; cancelling also clears
    /// the sticky command flag, so the first edit after switching back on is not swallowed as a
    /// command's own write. Switching on schedules nothing: the next chart-affecting edit or an
    /// explicit Refresh reconciles, so the switch itself costs no pass.
    /// </para>
    /// <para>
    /// <b>Persisted last.</b> The runtime switch is applied before the write, because the click must
    /// take effect even when the workbook cannot record it; a refused write is reported and the
    /// choice simply does not survive reopening. The write is the single
    /// <see cref="GanttAutoRefresh.SettingKey"/> row, so no other setting is touched.
    /// </para>
    /// </remarks>
    internal void SetAutoRefresh(bool enabled)
    {
        AutoRefreshPreferences.Shared.AutoRefreshEnabled = enabled;

        if (!enabled)
        {
            _eventWiring?.CancelPendingRefresh();
        }

        Dictionary<string, string> values = new(StringComparer.Ordinal)
        {
            [GanttAutoRefresh.SettingKey] = GanttAutoRefresh.Format(enabled),
        };
        ConfigWriteOutcome? write = _catalogueWriter?.WriteSettings(values);
        if (write is not null && !write.Succeeded)
        {
            PresentWarning($"Failed to persist the automatic refresh setting: {write.Refusal}");
        }

        InvalidateControl(RibbonControlIds.ToggleAutoRefresh);

        // The ribbon is a projection of the table and is never suspended. Cancelling the
        // pending timer above can therefore discard a projection queued by the last edit,
        // so flush one here to publish the switch's own state.
        RefreshAfterTableChange();

        // Deliberately no tab restore. The settings write rewrites the table in place
        // (ADR-0007 D4a), so it does not perturb the host's selection context and does not
        // activate the contextual Table Design tab; an unconditional ActivateTab here would
        // refocus a tab that never moved (owner report 2026-11-28).
    }

    /// <summary>
    /// Flips one column's visibility from the split button's menu: parsed through the Core
    /// contract (an unknown id is ignored), then applied, persisted and compensated through
    /// <see cref="ApplyHiddenColumns"/>. Never throws.
    /// </summary>
    /// <param name="selectionId">The selected item ID, or null in tests.</param>
    internal void ToggleColumnVisibility(string? selectionId)
    {
        if (!TryParseColumnItemId(selectionId, out string? columnName))
        {
            return;
        }

        ColumnVisibilityOutcome outcome = GanttColumnVisibility.Toggle(_hiddenColumns, columnName);
        if (!outcome.Succeeded)
        {
            // A resolved item id always names an offered column, so this branch is a
            // defensive stop rather than a user-facing refusal. The last-column refusal
            // was removed by ADR-0065 D1.
            return;
        }

        ApplyHiddenColumns(outcome.Hidden!);
    }

    /// <summary>
    /// Toggles the whole offered set from the split button's primary (R5.22, ADR-0065 D3):
    /// none hidden hides all six; any hidden — including a partial state — shows all six.
    /// Never throws.
    /// </summary>
    internal void ToggleAllColumnVisibility()
    {
        ColumnVisibilityOutcome outcome = GanttColumnVisibility.ToggleAll(_hiddenColumns);
        ApplyHiddenColumns(outcome.Hidden!);
    }

    /// <summary>
    /// The split button's primary label: the ACTION the next press will take, because a
    /// split button has no pressed state (ADR-0065 D3).
    /// </summary>
    /// <returns><c>Hide all columns</c> when none is hidden, otherwise <c>Show all columns</c>.</returns>
    internal string GetColumnVisibilityAllLabel() =>
        _hiddenColumns.Count == 0 ? "Hide all columns" : "Show all columns";

    /// <summary>
    /// Applies, persists and compensates one column-visibility change. Both the per-column
    /// row and the all/none primary go through this one path, so the sheet, the setting and
    /// the ribbon cannot describe different states. Never throws.
    /// </summary>
    /// <param name="next">The candidate hidden set from the Core contract.</param>
    /// <remarks>
    /// <para>
    /// <b>The worksheet is applied before the setting is written.</b> A persist that
    /// succeeded while the hide failed would record a choice the sheet does not show.
    /// </para>
    /// <para>
    /// <b>A refused persist is compensated.</b> The next Refresh measures the sheet, so a
    /// sheet left hidden while the setting still says visible would make the measurement pass
    /// a hidden column's zero width to the grid and refuse. The previous set is re-applied
    /// before the warning, so the two authorities stay together.
    /// </para>
    /// </remarks>
    private void ApplyHiddenColumns(IReadOnlySet<string> next)
    {
        ArgumentNullException.ThrowIfNull(next);

        IReadOnlySet<string> previous = _hiddenColumns;

        // ADR-0078 D4: applying through a null chart hides the columns on the workbook's FIRST
        // chart while the user is looking at another sheet. One resolution serves both the write
        // and its compensation, so the two cannot name different charts (plan §15.5 C7).
        if (!TryGetChartTarget(out GanttChartRef? chart))
        {
            _commandBoundary?.WriteTechnicalRecord(
                string.Create(
                    CultureInfo.InvariantCulture,
                    $"gantt.ribbon columns refused=no-active-chart chart=none requested={next.Count}"));
            PresentWarning("The column visibility could not be applied: no Gantt chart is active.");
            return;
        }

        ColumnVisibilityPortOutcome applied = _columnVisibilityPort is { } port
            ? port.Apply(next, chart)
            : ColumnVisibilityPortOutcome.Ok(next);
        if (!applied.Succeeded)
        {
            PresentWarning($"The column visibility could not be applied: {applied.Refusal}.");
            return;
        }

        Dictionary<string, string> values = new(StringComparer.Ordinal)
        {
            [GanttColumnVisibility.SettingKey] = GanttColumnVisibility.Format(next),
        };
        ConfigWriteOutcome? write = _catalogueWriter is { } writer
            ? WriteSettingsForActiveChart(writer, values)
            : null;
        if (write is not null && !write.Succeeded)
        {
            ColumnVisibilityPortOutcome restored = _columnVisibilityPort is { } restorePort
                ? restorePort.Apply(previous, chart)
                : ColumnVisibilityPortOutcome.Ok(previous);
            PresentWarning(
                restored.Succeeded
                    ? $"Failed to persist the column visibility: {write.Refusal}"
                    : $"Failed to persist the column visibility: {write.Refusal}; "
                        + $"the previous state could not be restored: {restored.Refusal}.");
            return;
        }

        _hiddenColumns = new HashSet<string>(next, StringComparer.Ordinal);
        _state = WithMeasurement(_state, MeasurePlot(_hiddenColumns));

        // A split button caches its primary and its menu rows separately: invalidate all
        // three surfaces together or the label/tick can keep saying the previous state.
        InvalidateControl(RibbonControlIds.ColumnsSplitButton);
        InvalidateControl(RibbonControlIds.ColumnVisibilityAll);
        InvalidateControl(RibbonControlIds.ColumnsMenu);
        foreach (string name in GanttColumnVisibility.ToggleableColumnNames)
        {
            InvalidateControl(RibbonControlIds.ColumnItemPrefix + GanttColumnVisibility.RibbonItemId(name));
        }

        // R5.27 increment 3: the width readout is lblPlotWidth again (the edit box that
        // replaced it is retired), and hiding a column changes the measured width it
        // reports, so the label must be invalidated with the column surfaces.
        InvalidateControl(RibbonControlIds.PlotWidthLabel);

        // Deliberately no tab restore: the settings write is in place (ADR-0007 D4a) and the
        // hide/unhide does not move the active tab. The restore was itself the reported
        // flicker (owner report 2026-11-28), so it is removed rather than fired
        // unconditionally.
        ScheduleAutomaticRefresh();
    }

    /// <summary>
    /// Parses an item ID back to a column name: the prefix stripped, then validated
    /// through the Core contract, so an id the dropdown never issued is ignored rather
    /// than toggling whatever its suffix happens to spell.
    /// </summary>
    /// <param name="itemId">The item ID, or null.</param>
    /// <param name="columnName">The column name when the id parses.</param>
    /// <returns>Whether the id names an offered column.</returns>
    private static bool TryParseColumnItemId(
        string? itemId,
        [System.Diagnostics.CodeAnalysis.NotNullWhen(true)] out string? columnName)
    {
        columnName = null;
        if (itemId is null
            || !itemId.StartsWith(RibbonControlIds.ColumnItemPrefix, StringComparison.Ordinal))
        {
            return false;
        }

        // The id suffix is a slug, not the display name (RibbonX ids reject a space),
        // so the Core resolver owns the inverse mapping.
        string candidate = itemId[RibbonControlIds.ColumnItemPrefix.Length..];
        return GanttColumnVisibility.TryResolveRibbonItemId(candidate, out columnName);
    }

    /// <summary>
    /// Seeds the hidden set from the live table, so the dropdown states what the sheet
    /// shows rather than what a stale setting claims. A refused read leaves the last
    /// known set alone: a tick is decoration, and losing it is better than reporting a
    /// hide that never happened.
    /// </summary>
    /// <remarks>
    /// <b>Refused when a wired locator names no chart (plan §16.10 C7c).</b> Seeding from the
    /// workbook's FIRST chart would tick boxes for a sheet the user is not looking at (ADR-0078 D4).
    /// A refused seed leaves the last known set standing, exactly as a host refusal does, because
    /// this read seeds a model rather than answering a write. A session with no locator keeps the
    /// plain read: that path has no chart to name and is the pre-activation and test path.
    /// </remarks>
    private void LoadColumnVisibilityFromWorksheet()
    {
        if (!TryGetChartTarget(out GanttChartRef? chart))
        {
            // No interpolation: this record carries no values, so no culture can reach it.
            _commandBoundary?.WriteTechnicalRecord(
                "gantt.ribbon columns seed refused=no-active-chart chart=none");
            return;
        }

        if (_columnVisibilityPort?.ReadHidden(chart) is not { Succeeded: true, Hidden: { } hidden })
        {
            return;
        }

        _hiddenColumns = new HashSet<string>(hidden, StringComparer.Ordinal);
    }

    /// <summary>
    /// Returns the item ID at <paramref name="index"/>: <c>Default</c> for the
    /// leading clear item, otherwise the position's enum name. Index 0 is
    /// always Default because the clear item is always offered. A pure read of
    /// the cached snapshot; an out-of-range index yields an empty string, which
    /// Excel treats as an empty item. Never throws.
    /// </summary>
    /// <param name="index">The zero-based item index.</param>
    internal string GetDescriptionLabelItemID(int index) =>
        RibbonDropdownProjection.GetDescriptionLabelItemID(_state, index);

    /// <summary>
    /// Returns the user-facing label at <paramref name="index"/> (R5.5 ruling
    /// 3: the enum name is never shown verbatim â€” <c>Inside</c> reads
    /// <c>Centre</c>, <c>None</c> reads <c>None (hide)</c>, and the splitter
    /// positions read as their meaning). A pure read of the cached snapshot; an
    /// out-of-range index yields an empty string. Never throws.
    /// </summary>
    /// <param name="index">The zero-based item index.</param>
    internal string GetDescriptionLabelItemLabel(int index) =>
        RibbonDropdownProjection.GetDescriptionLabelItemLabel(_state, index);

    /// <summary>
    /// Returns the selected item index: 0 (<c>Default</c>) when the row's cell
    /// is blank, otherwise one past the position's place in the projected
    /// options. A position outside the projected set resolves to
    /// <c>Default</c> rather than an unmatched index, because such a cell could
    /// only exist before this control existed. A pure read of the cached
    /// snapshot. Never throws.
    /// </summary>
    internal int GetDescriptionLabelSelectedIndex() =>
        RibbonDropdownProjection.GetDescriptionLabelSelectedIndex(_state);

    /// <summary>
    /// Applies one description-label selection to the selected row: the item ID is
    /// parsed through the catalogue (<c>Default</c> clears the cell, an unknown
    /// ID is refused â€” never defaulted), the command runs, and the ribbon
    /// refreshes so the dropdown reflects the written cell (R1.5 D3). Never
    /// throws.
    /// </summary>
    /// <param name="selectionId">The selected item ID, or null in tests.</param>
    internal void SetDescriptionLabelPosition(string? selectionId)
    {
        if (!EntityTypeCatalog.TryParseLabelSelection(selectionId, out GanttLabelPosition? position))
        {
            return;
        }

        SetDescriptionLabelCommand.RunForExcel(position);
        Refresh();
    }

    /// <summary>
    /// Returns how many items the custom-style dropdown offers: a leading
    /// <c>None</c> clear item plus the user-created (non-built-in) style keys
    /// of the configuration registry in catalogue order (R5.6a). Always at
    /// least 1 so Excel never queries an out-of-range index. A pure read of
    /// the cached snapshot. Never throws.
    /// </summary>
    internal int GetCustomStyleCount() => RibbonDropdownProjection.GetCustomStyleCount(_state);

    /// <summary>
    /// Returns how many user-created (non-built-in) style keys the registry holds,
    /// excluding the leading <c>None</c> clear item (final review finding 1). The
    /// style-row gates bind to this count; <see cref="GetCustomStyleCount"/> adds
    /// exactly one to it, and <c>CustomStyleRibbonTests</c> pins that relationship
    /// so a projection change cannot silently move the last row. A pure read of the
    /// cached snapshot. Never throws.
    /// </summary>
    internal int GetUserCustomStyleCount() => RibbonDropdownProjection.GetUserCustomStyleCount(_state);

    /// <summary>
    /// Returns the item ID at <paramref name="index"/>: <c>None</c> for the
    /// leading clear item (blank key clears the row's StyleKey cell),
    /// otherwise the style key itself. A pure read of the cached snapshot.
    /// Never throws.
    /// </summary>
    /// <param name="index">The zero-based item index.</param>
    internal string GetCustomStyleItemID(int index) =>
        RibbonDropdownProjection.GetCustomStyleItemID(_state, index);

    /// <summary>
    /// Returns the user-facing label at <paramref name="index"/>: <c>None</c>
    /// for the clear item, otherwise the style key shown verbatim. A pure
    /// read of the cached snapshot. Never throws.
    /// </summary>
    /// <param name="index">The zero-based item index.</param>
    internal string GetCustomStyleItemLabel(int index) =>
        RibbonDropdownProjection.GetCustomStyleItemLabel(_state, index);

    /// <summary>
    /// Gets whether the custom-style menu may offer choices (R5.27 increment 3): one
    /// style-key row is selected and at least one user-created style exists. Delegates to
    /// the snapshot so the rows and the gate truth table cannot disagree.
    /// </summary>
    internal bool IsCustomStyleMenuAvailable() => _state.IsCustomStyleMenuAvailable;

    /// <summary>
    /// Gets whether the chart carries any user-created style (R5.28 increment 5, ruling
    /// D2). This reads the user-created list through
    /// <see cref="GetUserCustomStyleCount"/>, never <see cref="GetCustomStyleCount"/>,
    /// which always includes the leading <c>None</c> row; the off-by-one is removed
    /// rather than adjusted. A pure read of the cached snapshot. Never throws.
    /// </summary>
    internal bool HasUserCustomStyles() => GetUserCustomStyleCount() > 0;

    /// <summary>
    /// Gets whether the style list is on a live chart (R5.28 increment 5, ruling D2):
    /// the chart arm a style row needs before row 1 may show the <c>None</c> clear item.
    /// A pure read of the cached snapshot. Never throws.
    /// </summary>
    internal bool IsCustomStyleListVisible() =>
        _state.HasActiveWorkbook && _state.SheetInitialised && _state.ActiveSheetIsGanttSheet;

    /// <summary>
    /// Returns the selected item index: 0 for <c>None</c> when the cell is
    /// blank, names a built-in preset, or no single style-key row is
    /// selected; otherwise the row's stored custom key's place in the
    /// projected options plus 1. Excel's dropDown requires a valid
    /// zero-based index, so -1 is never returned (matching the date-label
    /// and description-label dropdowns). A pure read of the cached
    /// snapshot. Never throws.
    /// </summary>
    internal int GetCustomStyleSelectedIndex() =>
        RibbonDropdownProjection.GetCustomStyleSelectedIndex(_state);

    /// <summary>
    /// Applies one custom-style selection to the selected row: <c>None</c>
    /// clears the row's StyleKey cell, otherwise the item ID IS the style
    /// key. The command runs and the ribbon refreshes so the dropdown
    /// reflects the written cell (R1.5 D3). Never throws.
    /// </summary>
    /// <param name="styleKey">The selected item ID (<c>None</c> clears), or null in tests.</param>
    /// <remarks>
    /// Virtual so the style-row pick contract test can observe the assignment without an
    /// Excel session: the production body runs the workbook command, which has no seam.
    /// </remarks>
    internal virtual void SetCustomStyleKey(string? styleKey)
    {
        if (string.IsNullOrWhiteSpace(styleKey) || styleKey == RibbonDropdownProjection.NoneItem)
        {
            styleKey = string.Empty;
        }

        SetStyleKeyCommand.RunForExcel(styleKey.Trim());
        Refresh();
    }

    /// <summary>
    /// Returns how many items the date-label dropdown offers: the
    /// selected row's allowed date-label choices, projected from its
    /// <c>Type</c> (R5.14 D1/D4 â€” the projected set already includes
    /// <c>Auto</c>, so there is no separate leading clear item). A
    /// pure read of the cached snapshot. Never throws.
    /// </summary>
    internal int GetDateLabelCount() => RibbonDropdownProjection.GetDateLabelCount(_state);

    /// <summary>
    /// Returns the item ID at <paramref name="index"/>: the leading
    /// <c>Auto</c> choice carries the <c>Default</c> clear-ID (selecting
    /// it clears the cell to blank = Auto per R5.14 D3), and every other
    /// choice carries its enum name. A pure read of the cached snapshot;
    /// an out-of-range index yields an empty string, which Excel treats
    /// as an empty item. Never throws.
    /// </summary>
    /// <param name="index">The zero-based item index.</param>
    internal string GetDateLabelItemID(int index) =>
        RibbonDropdownProjection.GetDateLabelItemID(_state, index);

    /// <summary>
    /// Returns the user-facing label at <paramref name="index"/> (the
    /// enum name is never shown verbatim; <see cref="RibbonDropdownProjection.DateLabelDisplayText"/>
    /// is the single wording authority). A pure read of the cached
    /// snapshot; an out-of-range index yields an empty string. Never throws.
    /// </summary>
    /// <param name="index">The zero-based item index.</param>
    internal string GetDateLabelItemLabel(int index) =>
        RibbonDropdownProjection.GetDateLabelItemLabel(_state, index);

    /// <summary>
    /// Returns the selected item index: <c>Auto</c> (index 0) when the
    /// row's cell is blank, otherwise the choice's place in the projected
    /// options. A blank cell reads as Auto (R5.14 D3), and an out-of-set
    /// position â€” only possible for a stale cell â€” also reads as Auto. A
    /// pure read of the cached snapshot. Never throws.
    /// </summary>
    internal int GetDateLabelSelectedIndex() => RibbonDropdownProjection.GetDateLabelSelectedIndex(_state);

    /// <summary>
    /// Applies one date-label selection to the selected row. The
    /// dropdown carries one of two vocabularies (owner ruling
    /// 2026-10-14): for a delineator row the item is a position,
    /// parsed through the catalogue (<c>Default</c> clears the cell
    /// to blank = Auto, an unknown ID is refused â€” never defaulted)
    /// and the placement command runs; for every other dated type
    /// the item is a which-date choice and the date-label command
    /// runs. The ribbon then refreshes so the dropdown reflects the
    /// written cell (R1.5 D3). Never throws.
    /// </summary>
    /// <param name="selectionId">The selected item ID, or null in tests.</param>
    internal void SetDateLabelPosition(string? selectionId)
    {
        if (_state.DateLabelPlacementSelectionAvailable
            && _state.DateLabelPlacementOptions is { Count: > 0 }
            && EntityTypeCatalog.TryParseDateLabelPlacementSelection(
                selectionId,
                out GanttLabelPosition? placement))
        {
            SetDateLabelPlacementCommand.RunForExcel(placement);
            Refresh();
            return;
        }

        if (!EntityTypeCatalog.TryParseDateLabelSelection(selectionId, out GanttDateLabelPosition? position))
        {
            return;
        }

        SetDateLabelCommand.RunForExcel(position);
        Refresh();
    }

    /// <summary>
    /// Invalidates the whole Ribbon so Excel re-queries every dynamic getter
    /// against the current snapshot. A no-op without a handle; a failing
    /// <c>Invalidate</c> degrades to no invalidation. Never throws.
    /// </summary>
    internal void Invalidate() => InvokeRibbon(ribbon => ribbon.Invalidate());

    /// <summary>
    /// Invalidates a single Ribbon control so Excel re-queries its dynamic
    /// getters. A null or whitespace control ID is a no-op (nothing can be
    /// addressed), and a failing call degrades to no invalidation. Never
    /// throws.
    /// </summary>
    /// <param name="controlId">The Ribbon control ID to invalidate.</param>
    internal void InvalidateControl(string? controlId)
    {
        if (string.IsNullOrWhiteSpace(controlId))
        {
            return;
        }

        InvokeRibbon(ribbon => ribbon.InvalidateControl(controlId));
    }

    /// <summary>
    /// Resets the singleton and releases everything it holds: the event
    /// subscription (detached exactly once), the ribbon handle, the injected
    /// sources, and the snapshot. Called by <see cref="AddInHost.AutoClose"/> so
    /// the next Excel session starts fresh and unload leaves no COM connection
    /// behind (docs/03-ROADMAP.md R1.6).
    /// </summary>
    internal static void Reset()
    {
        lock (_instanceGate)
        {
            _instance?.Teardown();
            _instance = null;
        }
    }

    private RibbonState CaptureSnapshot(RibbonState previous, SnapshotProbeFacts facts)
    {
        SnapshotSources sources = new(
            ApplicationAdapter: _applicationAdapter,
            LogAvailableSource: _logAvailabilitySource,
            SelectionIdentifier: _selectionIdentifier,
            TableReader: ActiveTableReader(),
            CatalogueReader: _catalogueReader,
            LastTableRows: _lastTableRows,
            CommandBoundary: _commandBoundary);

        return RibbonSnapshotFactory.Capture(sources, previous, facts);
    }

    /// <summary>
    /// Handles one selection change: re-captures the snapshot and invalidates
    /// the description-label, date-label, and custom-style dropdowns and the two
    /// shape-lock buttons. Only those five controls are invalidated, so moving
    /// the selection does not re-query every getter on the ribbon. Never throws.
    /// </summary>
    /// <remarks>
    /// <b>The shape buttons are not optional here.</b> Their enablement is not in
    /// <see cref="RibbonState"/>: "Unlock shape" asks whether the current selection is
    /// one shape this add-in drew, and "Lock shapes" whether anything is unlocked. Excel
    /// caches a button's <c>getEnabled</c> result from load or the last invalidation, so
    /// without these two lines the pair keeps the state it had when the ribbon was
    /// built â€” disabled, because nothing was selected then â€” no matter what the user
    /// clicks afterwards. Reported live 2026-11-09: "ribbon buttons for lock and unlock
    /// shapes are disabled yet everything is locked, why can i not unlock them". The
    /// only other invalidation for them is inside the two commands, and neither can run
    /// until the button is enabled, so the pair could never enable itself.
    /// </remarks>
    private void OnSelectionChanged()
    {
        // CA1031: runs inside an Excel event dispatch; a failure must not
        // escape into Excel.
#pragma warning disable CA1031
        try
        {
            _state = CaptureSnapshot(
                _state,
                new SnapshotProbeFacts(SheetInitialised: _state.SheetInitialised));
            InvalidateControl(RibbonControlIds.DescriptionLabel);
            InvalidateControl(RibbonControlIds.DateLabel);
            // R5.27 increment 3: the style menu is a bank of projected rows now, so every
            // row label and visibility must repaint with the new snapshot.
            foreach (string rowId in RibbonControlIds.CustomStyleRowIds())
            {
                InvalidateControl(rowId);
            }

            // R5.9b: the structural gates follow the active row, so moving the
            // cursor must re-ask them; without these five lines Excel keeps the
            // state each button had when the ribbon was built.
            InvalidateControl(RibbonControlIds.PromoteToParent);
            InvalidateControl(RibbonControlIds.DemoteToChild);
            InvalidateControl(RibbonControlIds.MoveUp);
            InvalidateControl(RibbonControlIds.MoveDown);
            InvalidateControl(RibbonControlIds.Remove);

            // The two toggles report state rather than selection, but a command can change
            // either from anywhere, and Excel only re-asks getPressed on an invalidation.
            InvalidateControl(RibbonControlIds.ToggleChartLock);
            InvalidateControl(RibbonControlIds.ToggleCellLock);
        }
        catch
        {
            // Intentionally empty: the snapshot is unchanged and the next
            // refresh re-reads the selection.
        }
#pragma warning restore CA1031
    }

    /// <summary>
    /// Handles one sheet activation (R5.16b, ADR-0058). A sheet change is not a
    /// chart-affecting edit, so nothing is rendered here; the workbook is
    /// re-read so the active-sheet gate reflects the sheet the user just
    /// entered, and <see cref="Refresh"/> then restores the add-in tab when the
    /// Gantt sheet is the active one. Never throws.
    /// </summary>
    /// <remarks>
    /// CR05a: pending accepted work is NOT cancelled here. An edit accepted for chart A
    /// still completes for A after the user activates chart B; navigation alone renders
    /// nothing. Workbook activation/state-change still cancel pending work (CR05b).
    /// </remarks>
    private void OnSheetActivated()
    {
        // The read happens first, so the chart-entry reconcile sees the entered chart's marker
        // (R5.26 D3/D4). Refresh is a snapshot read, not a chart render, so entry still renders
        // nothing (ADR-0058).
        Refresh();
        ReconcileProtection();
    }

    /// <summary>
    /// Makes the add-in tab the active tab when the Gantt sheet is the active
    /// sheet and the surface is <see cref="RibbonMode.Ready"/> (owner ruling
    /// D-4, ADR-0058). Called at the end of every refresh and on every sheet
    /// activation â€” never from a selection change, so the user is not pulled
    /// away from the tab they chose. <c>ActivateTab</c> signals S_FALSE and
    /// changes nothing while the ribbon is collapsed, so there is no error to
    /// surface. Never throws.
    /// </summary>
    internal void ActivateGanttTab()
    {
        RibbonState state = _state;
        if (state.Mode != RibbonMode.Ready || !state.ActiveSheetIsGanttSheet)
        {
            return;
        }

        InvokeRibbon(ribbon => ribbon.ActivateTab(RibbonControlIds.Tab));
    }

    /// <summary>
    /// Handles one workbook activation: the activation-only reconcile (R5.26 D2/D3/D4/D7) plus a
    /// snapshot refresh, with no chart render and no scheduled pass.
    /// </summary>
    /// <remarks>
    /// The fixed order is: forget the previous session's arming and workbook-scoped facts, reset the
    /// two protection toggles, read the configuration once, reconcile the active chart, then repaint
    /// the ribbon from that same read. The toggles are reset BEFORE the protect so a
    /// <c>ChartLocked=false</c> from the previous workbook cannot decide this workbook's
    /// <c>DrawingObjects</c> (review finding 4). Deactivate and new-workbook stay on
    /// <see cref="OnWorkbookStateChanged"/> and never reach this path.
    /// </remarks>
    private void OnWorkbookActivated()
    {
        _eventWiring?.CancelPendingRefresh();
        RefreshSheetCommand.ResetDeltaCache();

        // The persisted switches and the chart-current fact belong to the workbook that is now
        // active, exactly as on any other workbook change.
        _seedPersistedSwitches = true;
        AdvanceWorkbookGeneration();
        ClearAcceptedFacts();

        RefreshSheetCommand.ResetProtectionArming();
        ProtectionPreferences.Shared.Reset();

        LoadPlotSettingsFromWorkbook();
        ReconcileProtection();
        Refresh(reloadSettings: false);
    }

    /// <summary>
    /// Handles one workbook-state change: a single refresh (snapshot capture
    /// plus one ribbon invalidation). Never throws.
    /// </summary>
    /// <remarks>
    /// This is the deactivate/new-workbook path. It deliberately does NOT reconcile protection: a
    /// deactivation names the workbook being left, and reconciling there would run the release/
    /// protect cycle twice per switch (review finding 2, R5.26 D2). Activation has its own
    /// subscription and handler above.
    /// </remarks>
    private void OnWorkbookStateChanged()
    {
        _eventWiring?.CancelPendingRefresh();
        RefreshSheetCommand.ResetDeltaCache();

        // R5.20: the switch belongs to the workbook, so the next settings read adopts this
        // workbook's stored value before the refresh below runs.
        _seedPersistedSwitches = true;

        // ADR-0055: the workbook the user has switched to may be protected from an earlier session,
        // whose UserInterfaceOnly did not survive the reopen. Forgetting the arming makes the next
        // refresh release and re-apply the protection on the sheet it actually has.
        RefreshSheetCommand.ResetProtectionArming();

        // R5.26 D7: the two toggles describe ONE sheet's protection. Without this reset a
        // ChartLocked=false set in the previous workbook decides this workbook's DrawingObjects,
        // so an open would re-protect with a weaker chart lock the user never chose here. Reset
        // BEFORE any protect runs in the refresh below.
        ProtectionPreferences.Shared.Reset();

        // R8.8: the chart-current fact belongs to the workbook it was recorded for, so a
        // switch clears it until the new workbook's first completed refresh marks its own.
        // R9.4: the scene identifiers are cleared with it, because a current render must always
        // carry its identifier set and a stale set from the previous workbook would be a false
        // authority for the duplicate proof.
        AdvanceWorkbookGeneration();
        ClearAcceptedFacts();

        Refresh();
    }

    /// <summary>
    /// Applies <paramref name="action"/> to the ribbon handle when one is
    /// available. Never throws.
    /// </summary>
    /// <param name="action">The ribbon operation to perform.</param>
    private void InvokeRibbon(Action<IRibbonUI> action)
    {
        IRibbonUI? ribbon = _ribbon;
        if (ribbon is null)
        {
            return;
        }

        // CA1031: a failing ribbon call must never propagate into Excel â€” the
        // only consequence is a stale control until the next invalidation.
#pragma warning disable CA1031
        try
        {
            action(ribbon);
        }
        catch
        {
            // Intentionally empty: see the invalidation rationale above.
        }
#pragma warning restore CA1031
    }

    /// <summary>
    /// Releases session state on <see cref="Reset"/>: detaches the subscription
    /// first, then drops every injected reference and the snapshot.
    /// </summary>
    private void Teardown()
    {
        _eventWiring?.DetachAll();
        _eventWiring = null;
        _ribbon = null;
        _applicationAdapter = null;
        _logAvailabilitySource = null;
        _selectionIdentifier = null;
        _catalogueWriter = null;
        _catalogueReader = null;
        _tableReader = null;
        _chartLocator = null;
        _panelGridMeasurementPort = null;
        _columnVisibilityPort = null;
        _protectionReconciler = null;
        _activeChartProtectsGanttSheet = null;
        _hiddenColumns = new HashSet<string>(StringComparer.Ordinal);

        // The presenters are restored to their defaults too. An injected
        // presenter is a test seam: leaving it in place would let one test's
        // collector receive another test's message, which is how a warning
        // test passes for the wrong reason.
        _errorPresenter = CommandErrorDialog.Show;
        _warningPresenter = RibbonStatusBar.Warn;
        _commandBoundary = CommandBoundary.Instance;
        AutoRefreshPreferences.Shared.AutoRefreshEnabled = true;

        _state = RibbonState.Initial;
        AdvanceWorkbookGeneration();
        ClearAcceptedFacts();

    }
}
