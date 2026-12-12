using GanttCreator.Core;
using GanttCreator.Core.Scene;

namespace GanttCreator.AddIn;

/// <summary>Plot layout setters for the ribbon, extracted from <see cref="RibbonStateService"/>.</summary>
internal sealed class RibbonPlotSettings
{
    private readonly Func<RibbonState> _getState;
    private readonly Action<RibbonState> _setState;
    private readonly RibbonPlotMeasurement _measurement;
    private readonly Func<IReadOnlySet<string>> _hiddenColumns;
    private readonly Func<bool> _persistLayout;
    private readonly Func<Dictionary<string, string>, string, bool> _tryWriteSettings;
    private readonly Action _invalidate;
    private readonly Action _repaintDurationControls;
    private readonly Action<string?> _invalidateControl;

    internal RibbonPlotSettings(
        Func<RibbonState> getState,
        Action<RibbonState> setState,
        RibbonPlotMeasurement measurement,
        Func<IReadOnlySet<string>> hiddenColumns,
        Func<bool> persistLayout,
        Func<Dictionary<string, string>, string, bool> tryWriteSettings,
        Action invalidate,
        Action repaintDurationControls,
        Action<string?> invalidateControl)
    {
        _getState = getState;
        _setState = setState;
        _measurement = measurement;
        _hiddenColumns = hiddenColumns;
        _persistLayout = persistLayout;
        _tryWriteSettings = tryWriteSettings;
        _invalidate = invalidate;
        _repaintDurationControls = repaintDurationControls;
        _invalidateControl = invalidateControl;
    }

    /// <summary>
    /// Commits a user-selected plot time scale (R5.2). The value is validated
    /// against the closed <see cref="GanttTimeScale"/> set, so an unknown scale
    /// is refused rather than defaulted: a silently wrong scale would redraw the
    /// whole period band with the wrong calendar unit.
    /// <para>
    /// The month band carries two label forms, so the dropdown's two Month rows
    /// name one explicitly through <paramref name="periodLabelFormat"/>. A
    /// suffix-less selection (<c>Quarter</c>, <c>Week</c>) passes null and takes
    /// the scale's canonical form; a named form the scale cannot carry is
    /// refused rather than coerced, and an incompatible stored form is
    /// normalised, so the stored pair the catalogue reader validates is always
    /// one the dropdown could have produced.
    /// </para>
    /// Persists through the injected catalogue writer so it survives a
    /// close/reopen, and updates the in-memory state immediately since the
    /// commit happens outside a workbook load. Never refreshes the chart: the
    /// next Refresh chart applies the stored scale.
    /// </summary>
    /// <param name="timeScale">The selected scale, or null when the dropdown reported none.</param>
    /// <param name="periodLabelFormat">
    /// The explicitly selected label format, or null when the selection names
    /// only the scale.
    /// </param>
    internal void SetTimeScale(GanttTimeScale? timeScale, GanttPeriodLabelFormat? periodLabelFormat = null)
    {
        if (timeScale is not GanttTimeScale scale)
        {
            return;
        }

        // A named form the scale cannot carry is refused, not coerced: storing
        // it would write a pair the catalogue reader rejects.
        if (periodLabelFormat is GanttPeriodLabelFormat requested
            && !GanttChartSettings.IsCompatible(scale, requested))
        {
            return;
        }

        // The pair is normalised here, not at persist time, so the dropdown and
        // the stored setting agree the moment the selection changes.
        GanttPeriodLabelFormat format = periodLabelFormat is GanttPeriodLabelFormat selected
            ? selected
            : GanttChartSettings.IsCompatible(scale, _getState().PeriodLabelFormat)
                ? _getState().PeriodLabelFormat
                : PlotRangeProjection.CanonicalPeriodLabelFormat(scale);

        _setState(_getState() with { TimeScale = scale, PeriodLabelFormat = format });

        // R5.1a: the layout commit carries only the layout keys, so it cannot
        // rewrite the plot dates from a stale snapshot. A refused write leaves
        // the in-memory value standing and tells the user (TryWriteSettings).
        _ = _persistLayout();

        _invalidate();
    }

    /// <summary>
    /// Commits the duration display mode (R5.25).
    /// </summary>
    /// <param name="mode">The selected mode, or null when the control reported none.</param>
    /// <remarks>
    /// The mode is chart presentation, so the write goes through the same chart-scoped
    /// path every other ribbon setting uses (ADR-0078 D5): a duplicated chart keeps its own
    /// value and the default chart writes the global row. A refused write restores the
    /// in-memory value and tells the user; a successful one schedules the coalesced pass,
    /// so the `Duration` column re-reads in the new mode without a manual Refresh.
    /// </remarks>
    internal void SetDurationMode(GanttDurationMode? mode)
    {
        if (mode is not GanttDurationMode selected)
        {
            return;
        }

        if (selected == _getState().DurationMode)
        {
            // Nothing to write, but Excel caches the label and both pressed states from the last
            // invalidation. A ribbon showing the wrong mode must still be repainted, or the user
            // cannot re-select the mode the control claims is already active (live defect
            // 2026-12-02: the working-day mode rendered but the toggles read calendar days).
            _repaintDurationControls();
            return;
        }

        GanttDurationMode previous = _getState().DurationMode;
        _setState(_getState() with { DurationMode = selected });

        if (!_tryWriteSettings(
                new Dictionary<string, string>(StringComparer.Ordinal)
                {
                    [GanttDurationModes.SettingKey] = selected.ToString(),
                },
                "The duration display mode could not be saved."))
        {
            // The refusal restored the previous mode, so the three controls must show that value
            // again rather than the one the user just picked.
            _setState(_getState() with { DurationMode = previous });
            _repaintDurationControls();
            return;
        }

        _repaintDurationControls();
    }

    /// <summary>
    /// Re-asks the ribbon for the duration split button's label and both toggles' pressed state (R5.25).
    /// </summary>
    /// <remarks>
    /// Excel re-queries <c>getLabel</c> and <c>getPressed</c> only on an invalidation, and a
    /// <c>toggleButton</c> is independent rather than a radio member, so a click that unpicks it
    /// leaves the pair visibly inconsistent unless it is repainted. The mode is written from the
    /// split primary, either toggle and the workbook read, so all three go through this one method
    /// and cannot drift apart.
    /// </remarks>
    internal void RepaintDurationModeControls()
    {
        _invalidateControl(RibbonControlIds.DurationModePrimary);
        _invalidateControl(RibbonControlIds.DurationModeCalendar);
        _invalidateControl(RibbonControlIds.DurationModeWorking);
    }

    /// <summary>
    /// Commits a user-selected plot margin preset (R5.2). The value is validated
    /// against the closed <see cref="GanttPlotMargin"/> set, so an unknown preset
    /// is refused rather than defaulted. When the preset is
    /// <see cref="GanttPlotMargin.Custom"/>, the currently stored custom
    /// centimetre value is carried through; a preset ignores it. Persists
    /// through the injected catalogue writer. Never refreshes the chart.
    /// </summary>
    /// <param name="margin">The selected margin preset, or null when the combobox reported none.</param>
    internal void SetMargin(GanttPlotMargin? margin)
    {
        if (margin is not GanttPlotMargin selected || _getState().IsCustomSize)
        {
            return;
        }

        double customCm = selected == GanttPlotMargin.Custom ? _getState().MarginCm : GanttPlotMargins.DefaultCustomCm;
        // Commit first, then re-measure: C# evaluates every `with`
        // initializer against the OLD snapshot, so measuring inside
        // the same expression would read the previous margin and
        // leave the width display one click behind (same two-step
        // shape as SetPreset, so the displayed figure and the
        // rendered plot cannot drift â€” R5.2 D4).
        _setState(_getState() with { Margin = selected, MarginCm = customCm });
        _setState(RibbonPlotMeasurement.WithMeasurement(_getState(), _measurement.MeasurePlot(_hiddenColumns())));

        _ = _persistLayout();

        _invalidate();
    }

    /// <summary>
    /// Commits a user-entered custom plot margin, in centimetres (R5.2). Used
    /// only when the stored preset is <see cref="GanttPlotMargin.Custom"/>; an
    /// out-of-range value is clamped to the permitted band rather than refused,
    /// so a stale stored value cannot break a Refresh. Persists through the
    /// injected catalogue writer. Never refreshes the chart.
    /// </summary>
    /// <param name="customCm">The custom margin, in centimetres.</param>
    internal void SetMarginCm(double customCm)
    {
        if (_getState().IsCustomSize)
        {
            return;
        }

        double clamped = Math.Clamp(customCm, GanttPlotMargins.MinimumCustomCm, GanttPlotMargins.MaximumCustomCm);
        if (!double.IsFinite(clamped))
        {
            clamped = GanttPlotMargins.DefaultCustomCm;
        }

        _setState(_getState() with { MarginCm = clamped });
        // Re-measure after the commit (see SetMargin) so the width
        // display tracks the new margin rather than the previous one.
        _setState(RibbonPlotMeasurement.WithMeasurement(_getState(), _measurement.MeasurePlot(_hiddenColumns())));

        _ = _persistLayout();

        _invalidate();
    }

    /// <summary>
    /// Commits a user-selected output size preset (R5.2). The value is validated
    /// against the closed <see cref="SizePresets"/> catalogue, so an unknown key
    /// is refused rather than defaulted: a silently wrong preset would render
    /// the chart on the wrong paper. Persists through the injected catalogue
    /// writer and recomputes the width/height displays from the new preset.
    /// Never refreshes the chart.
    /// </summary>
    /// <param name="preset">The selected preset, or null when none was supplied.</param>
    internal void SetPreset(SizePreset? preset)
    {
        if (preset is null)
        {
            return;
        }

        // The preset is committed first: C# evaluates every `with` initializer
        // against the OLD snapshot, so measuring inside the same expression
        // would read the previous (possibly null) preset and leave the width
        // display one click behind. The height comes straight from the preset.
        _setState(_getState() with { Preset = preset, IsCustomSize = SizePresets.IsCustom(preset) });
        _setState(RibbonPlotMeasurement.WithMeasurement(_getState(), _measurement.MeasurePlot(_hiddenColumns())));

        _ = _persistLayout();

        _invalidate();
    }

    /// <summary>
    /// Switches the size to Custom, adopting the width the user is looking at (R8.9).
    /// </summary>
    /// <remarks>
    /// The prefill is the <b>current composition width</b> — the active preset's width, or
    /// the stored Custom width when Custom is already in force — so a 16:9 user lands on the
    /// width they just saw rather than on a fixed default. A preset width always leaves a
    /// readable plot (it renders today), so the prefill needs no workable-minimum clamp.
    /// </remarks>
    internal void SetCustomSizeMode()
    {
        double widthCm = _getState().IsCustomSize
            ? CustomSizeCm.ClampWidth(_getState().SizeWidthCm)
            : CurrentCompositionWidthCm();

        _setState(_getState() with
        {
            IsCustomSize = true,
            SizeWidthCm = widthCm,
            Preset = SizePresets.Custom(CustomSizeCm.FromClampedWidth(widthCm)),
        });
        _setState(RibbonPlotMeasurement.WithMeasurement(_getState(), _measurement.MeasurePlot(_hiddenColumns())));

        _ = _persistLayout();

        _invalidate();
    }

    /// <summary>The composition width currently on screen, in centimetres.</summary>
    internal double CurrentCompositionWidthCm() =>
        _getState().Preset is { } preset
            ? preset.WidthPt / (10.0 * SizePresets.PointsPerMillimetre)
            : CustomSizeCm.DefaultWidthCm;

    /// <summary>
    /// Commits a custom width in centimetres, clamped to the band and to the smallest
    /// width that leaves a readable plot (R8.9).
    /// </summary>
    /// <param name="widthCm">The width the user typed.</param>
    /// <remarks>
    /// One host measurement serves three jobs: the workable minimum, the new plot width
    /// (computed from the measured panel, not re-measured) and the height mirror. A width
    /// that cannot leave a readable plot is corrected here rather than surfacing as the
    /// factory's shortfall refusal on the next refresh.
    /// </remarks>
    internal void SetSizeWidthCm(double widthCm)
    {
        PlotMeasurement measurement = _measurement.MeasurePlot(_hiddenColumns());
        double minimumCm = measurement.Measured
            ? measurement.WorkableMinimumWidthPt / (10.0 * SizePresets.PointsPerMillimetre)
            : CustomSizeCm.MinimumCm;
        double clamped = Math.Max(
            CustomSizeCm.ClampWidth(widthCm),
            Math.Max(CustomSizeCm.MinimumCm, minimumCm));

        SizePreset preset = SizePresets.Custom(CustomSizeCm.FromClampedWidth(clamped));
        _setState(RibbonPlotMeasurement.WithMeasurement(_getState() with { SizeWidthCm = clamped, Preset = preset }, measurement));
        _setState(WithPlotWidth(
            _getState(),
            measurement.Measured
                ? PlotGeometryResolver.MeasurePlotWidth(
                    preset,
                    measurement.PanelRightPt,
                    measurement.LeftChromePt,
                    measurement.RightChromePt)
                : null));

        _ = _persistLayout();
        _invalidate();
    }

    /// <summary>Applies a width the caller computed from a measurement.</summary>
    internal static RibbonState WithPlotWidth(RibbonState state, double? widthPt) =>
        widthPt is { } width ? state with { PlotWidthPt = width } : state;
}
