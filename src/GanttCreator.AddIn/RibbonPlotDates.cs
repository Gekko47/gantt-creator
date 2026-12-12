using GanttCreator.Core;

namespace GanttCreator.AddIn;

/// <summary>The two plot-date rows, so one invalidation helper serves both ends.</summary>
internal enum PlotDateRow
{
    /// <summary>The Start row: edit box, calendar button and Auto checkbox.</summary>
    Start,

    /// <summary>The Finish row: edit box, calendar button and Auto checkbox.</summary>
    Finish,
}

/// <summary>Plot date setters for the ribbon, extracted from the ribbon state service.</summary>
internal sealed class RibbonPlotDates
{
    private readonly Func<RibbonState> _getState;
    private readonly Action<RibbonState> _setState;
    private readonly Func<bool> _persistPlotRange;
    private readonly Action<string> _presentWarning;
    private readonly Action<PlotDateRow> _invalidatePlotDateRow;
    private readonly Func<PlotDatePickerRequest, DateOnly?> _showPlotDatePicker;
    private readonly Func<DateOnly> _today;

    internal RibbonPlotDates(
        Func<RibbonState> getState,
        Action<RibbonState> setState,
        Func<bool> persistPlotRange,
        Action<string> presentWarning,
        Action<PlotDateRow> invalidatePlotDateRow,
        Func<PlotDatePickerRequest, DateOnly?> showPlotDatePicker,
        Func<DateOnly> today)
    {
        _getState = getState;
        _setState = setState;
        _persistPlotRange = persistPlotRange;
        _presentWarning = presentWarning;
        _invalidatePlotDateRow = invalidatePlotDateRow;
        _showPlotDatePicker = showPlotDatePicker;
        _today = today;
    }

    /// <summary>
    /// Sets the plot-start end to the state Excel reports (fix plan ruling 2:
    /// the checkbox honours Excel's pressed state rather than blindly
    /// toggling). Entering AUTO keeps the last explicit date in memory so it
    /// is restored when the user returns to explicit, and persists DataRange
    /// immediately. Unchecking AUTO seeds the edit box from the CURRENT plot
    /// bound (the month-snapped chart bound the AUTO box was displaying, per
    /// the owner ruling 2026-10-08) â€” never from the stale stored date â€” and
    /// persists Explicit immediately, so the next Refresh renders exactly
    /// what the box shows and no volatile "armed but unpersisted" window
    /// remains. Only when no current bound is known does the uncheck arm the
    /// edit box without persisting, because an Explicit mode with no date
    /// would break the next Refresh. A stored explicit date is read only
    /// after a user edit: a valid edit replaces it, an invalid edit reverts
    /// to it. Never refreshes the chart.
    /// </summary>
    /// <param name="pressed">True when Excel reports the AUTO box checked.</param>
    internal void SetPlotStartAuto(bool pressed)
    {
        RibbonState previous = _getState();
        if (pressed)
        {
            _setState(_getState() with
            {
                PlotStartAuto = true,

                // Entering AUTO preserves the typed date in memory (fix plan
                // ruling 1): it is no longer cleared, so the disabled edit box
                // keeps showing it until the effective-date derivation replaces
                // it, and returning to explicit restores it.
                PlotStartDate = _getState().PlotStartDate,
                EffectivePlotStartDate = _getState().EffectivePlotStartDate,
            });
        }
        else
        {
            // Leaving AUTO: seed BOTH the stored and the display date from
            // the current plot bound when one is known. The stored date is
            // deliberately NOT reused: it may predate the latest data, and
            // the box was showing the bound, so Explicit must start from
            // what the user saw. A parseable bound (always dd/MM-yy from
            // the derivation, but parsed defensively) persists at once.
            if (PlotRangeResolver.TryParsePlotDate(_getState().EffectivePlotStartDate, out DateOnly bound))
            {
                string seeded = GanttDateFormatting.FormatDdMMMyy(bound);

                // The seeded start is checked against the finish BEFORE the
                // state is committed, for the same reason as the date commit:
                // an inverted range must not reach ValidateSettings.
                if (!PlotRangeProjection.TryAcceptExplicitStart(_getState(), seeded, out string? warning))
                {
                    _presentWarning(warning!);
                    _invalidatePlotDateRow(PlotDateRow.Start);
                    return;
                }

                _setState(_getState() with
                {
                    PlotStartAuto = false,
                    PlotStartDate = seeded,
                    EffectivePlotStartDate = seeded,
                });
            }
            else
            {
                _setState(_getState() with
                {
                    PlotStartAuto = false,
                    PlotStartDate = _getState().PlotStartDate,
                    EffectivePlotStartDate = _getState().PlotStartDate,
                });

                if (string.IsNullOrWhiteSpace(_getState().PlotStartDate))
                {
                    // Nothing coherent to persist yet: the date commit owns the
                    // Explicit write. The row is still invalidated so the
                    // unchecked box and the enabled edit box repaint; without this
                    // the click's visual state never lands because ribbon getters
                    // only re-query on invalidate.
                    _invalidatePlotDateRow(PlotDateRow.Start);
                    return;
                }
            }
        }

        // R5.1a: a refused write restores the row, so the box cannot show a
        // date the workbook does not hold.
        if (!_persistPlotRange())
        {
            _setState(previous);
        }

        _invalidatePlotDateRow(PlotDateRow.Start);
    }

    /// <summary>
    /// Sets the plot-finish end to the state Excel reports (fix plan ruling 2:
    /// the checkbox honours Excel's pressed state rather than blindly
    /// toggling). Entering AUTO keeps the last explicit date in memory so it
    /// is restored when the user returns to explicit, and persists DataRange
    /// immediately. Unchecking AUTO seeds the edit box from the CURRENT plot
    /// bound (the month-snapped chart bound the AUTO box was displaying, per
    /// the owner ruling 2026-10-08) â€” never from the stale stored date â€” and
    /// persists Explicit immediately, so the next Refresh renders exactly
    /// what the box shows and no volatile "armed but unpersisted" window
    /// remains. Only when no current bound is known does the uncheck arm the
    /// edit box without persisting, because an Explicit mode with no date
    /// would break the next Refresh. A stored explicit date is read only
    /// after a user edit: a valid edit replaces it, an invalid edit reverts
    /// to it. Never refreshes the chart.
    /// </summary>
    /// <param name="pressed">True when Excel reports the AUTO box checked.</param>
    internal void SetPlotFinishAuto(bool pressed)
    {
        RibbonState previous = _getState();
        if (pressed)
        {
            _setState(_getState() with
            {
                PlotFinishAuto = true,
                PlotFinishDate = _getState().PlotFinishDate,
                EffectivePlotFinishDate = _getState().EffectivePlotFinishDate,
            });
        }
        else
        {
            // Leaving AUTO: seed BOTH the stored and the display date from
            // the current plot bound when one is known (see the start-end
            // note above for why the stored date is not reused).
            if (PlotRangeResolver.TryParsePlotDate(_getState().EffectivePlotFinishDate, out DateOnly bound))
            {
                string seeded = GanttDateFormatting.FormatDdMMMyy(bound);

                // The symmetric check: see SetPlotStartAuto for why the range
                // is checked BEFORE the state is committed.
                if (!PlotRangeProjection.TryAcceptExplicitFinish(_getState(), seeded, out string? warning))
                {
                    _presentWarning(warning!);
                    _invalidatePlotDateRow(PlotDateRow.Finish);
                    return;
                }

                _setState(_getState() with
                {
                    PlotFinishAuto = false,
                    PlotFinishDate = seeded,
                    EffectivePlotFinishDate = seeded,
                });
            }
            else
            {
                _setState(_getState() with
                {
                    PlotFinishAuto = false,
                    PlotFinishDate = _getState().PlotFinishDate,
                    EffectivePlotFinishDate = _getState().PlotFinishDate,
                });

                if (string.IsNullOrWhiteSpace(_getState().PlotFinishDate))
                {
                    // Nothing coherent to persist yet: the date commit owns the
                    // Explicit write. The row is still invalidated so the
                    // unchecked box and the enabled edit box repaint; without this
                    // the click's visual state never lands because ribbon getters
                    // only re-query on invalidate.
                    _invalidatePlotDateRow(PlotDateRow.Finish);
                    return;
                }
            }
        }

        // R5.1a: a refused write restores the row, so the box cannot show a
        // date the workbook does not hold.
        if (!_persistPlotRange())
        {
            _setState(previous);
        }

        _invalidatePlotDateRow(PlotDateRow.Finish);
    }

    /// <summary>Opens the start-date calendar and commits the picked date (R5.1a).</summary>
    internal void PickPlotStartDate() => PickPlotDate(PlotDateRow.Start);

    /// <summary>Opens the finish-date calendar and commits the picked date (R5.1a).</summary>
    internal void PickPlotFinishDate() => PickPlotDate(PlotDateRow.Finish);

    /// <summary>
    /// Shows the picker for one end and commits the result through the normal
    /// date setter, so parse, inversion check, persistence and scheduling stay one
    /// path.
    /// </summary>
    /// <param name="row">The end being edited.</param>
    /// <remarks>
    /// Bounds come from the opposite end's EFFECTIVE date, which is what the
    /// disabled box already shows; the calendar therefore cannot normally offer an
    /// inverted pair, and the commit-time check still guards the keyboard path. A
    /// cancelled dialog, or a pick equal to the date already in force, changes
    /// nothing: no state, no write, no pass, no invalidation.
    /// </remarks>
    private void PickPlotDate(PlotDateRow row)
    {
        bool start = row == PlotDateRow.Start;
        if (start ? _getState().PlotStartAuto : _getState().PlotFinishAuto)
        {
            // The button is disabled in AUTO mode; a callback that still arrives
            // must not open a picker whose result the row would ignore.
            return;
        }

        string effective = start ? _getState().EffectivePlotStartDate : _getState().EffectivePlotFinishDate;
        DateOnly initial = PlotRangeResolver.TryParsePlotDate(effective, out DateOnly parsed)
            ? parsed
            : _today();

        string opposite = start ? _getState().EffectivePlotFinishDate : _getState().EffectivePlotStartDate;
        DateOnly? bound = PlotRangeResolver.TryParsePlotDate(opposite, out DateOnly oppositeDate)
            ? oppositeDate
            : null;
        DateOnly? minimum = start ? null : bound;
        DateOnly? maximum = start ? bound : null;

        PlotDatePickerRequest request = new(
            start ? "Plot start date" : "Plot finish date",
            initial,
            minimum,
            maximum);

        if (_showPlotDatePicker(request) is not DateOnly picked)
        {
            return;
        }

        string text = GanttDateFormatting.FormatDdMMMyy(picked);
        if (string.Equals(text, effective, StringComparison.Ordinal))
        {
            return;
        }

        if (start)
        {
            SetPlotStartDate(text);
        }
        else
        {
            SetPlotFinishDate(text);
        }
    }

    /// <summary>
    /// Commits a user-typed plot-start date in explicit mode. Parses the exact
    /// plot-date input (dd-MMM-yy, dd/MM/yyyy legacy, plus the bare Excel serial
    /// the edit box echoes back), normalises it to dd-MMM-yy for storage, and
    /// pivots the start end to Explicit.
    /// <para>
    /// R5.1a D5: a blank entry is a SILENT revert — the stored date and the mode
    /// are untouched, nothing is written and nothing is scheduled — because
    /// clearing a box is "no input", not an instruction to switch the end to
    /// Auto (which would be a settings round-trip plus a full rebuild, and would
    /// duplicate the Auto checkbox beside it).
    /// </para>
    /// <para>
    /// R5.1a D6: the inversion check runs before the state commit, before the
    /// write and before any pass is scheduled, so a refused pair never reaches
    /// the workbook or the renderer. A successful commit persists the plot-range
    /// keys and schedules the coalesced automatic pass (R5.1a D1); a refused
    /// write restores the previous row, so the box never shows a date the
    /// workbook does not hold.
    /// </para>
    /// </summary>
    /// <param name="dateText">The user-entered explicit plot start date text.</param>
    internal void SetPlotStartDate(string dateText)
    {
        if (string.IsNullOrWhiteSpace(dateText))
        {
            _invalidatePlotDateRow(PlotDateRow.Start);
            return;
        }

        if (!PlotRangeResolver.TryParsePlotDate(dateText, out DateOnly parsed))
        {
            // R5.1 D3: a mode-change warning follows the R2.6 message
            // discipline -- it says what was wrong and what to do. Silently
            // reverting leaves the user pressing OK on a box that never
            // took their value, with nothing to say why.
            _presentWarning(
                $"'{dateText}' is not a plot start date. Use dd-MMM-yy, for example 10-Jan-26. "
                + "The previous start date has been kept.");
            _invalidatePlotDateRow(PlotDateRow.Start);
            return;
        }

        string normalised = GanttDateFormatting.FormatDdMMMyy(parsed);

        // The range is checked BEFORE the state is committed, so an inverted
        // range changes neither the in-memory state nor the workbook, and it
        // never reaches the write or the refresh.
        if (!PlotRangeProjection.TryAcceptExplicitStart(_getState(), normalised, out string? warning))
        {
            _presentWarning(warning!);
            _invalidatePlotDateRow(PlotDateRow.Start);
            return;
        }

        RibbonState previous = _getState();
        _setState(_getState() with
        {
            PlotStartAuto = false,
            PlotStartDate = normalised,
            EffectivePlotStartDate = normalised,
        });

        if (!_persistPlotRange())
        {
            _setState(previous);
        }

        _invalidatePlotDateRow(PlotDateRow.Start);
    }

    /// <summary>
    /// Commits a user-typed plot-finish date in explicit mode. Parses the exact
    /// plot-date input (dd-MMM-yy, dd/MM/yyyy legacy, plus the bare Excel serial
    /// the edit box echoes back), normalises it to dd-MMM-yy for storage, and
    /// pivots the finish end to Explicit.
    /// <para>
    /// R5.1a D5: a blank entry is a silent revert, exactly as on the start end.
    /// </para>
    /// <para>
    /// R5.1a D6: the inversion check runs before the state commit, the write and
    /// any pass scheduling; a refused write restores the previous row.
    /// </para>
    /// </summary>
    /// <param name="dateText">The user-entered explicit plot finish date text.</param>
    internal void SetPlotFinishDate(string dateText)
    {
        if (string.IsNullOrWhiteSpace(dateText))
        {
            _invalidatePlotDateRow(PlotDateRow.Finish);
            return;
        }

        if (!PlotRangeResolver.TryParsePlotDate(dateText, out DateOnly parsed))
        {
            // R5.1 D3: the same actionable warning the start date gives. See
            // SetPlotStartDate for why a silent revert is not enough.
            _presentWarning(
                $"'{dateText}' is not a plot finish date. Use dd-MMM-yy, for example 10-Jan-26. "
                + "The previous finish date has been kept.");
            _invalidatePlotDateRow(PlotDateRow.Finish);
            return;
        }

        string normalised = GanttDateFormatting.FormatDdMMMyy(parsed);

        // The symmetric check: see SetPlotStartDate for why the range is
        // checked BEFORE the state is committed rather than left to
        // ValidateSettings.
        if (!PlotRangeProjection.TryAcceptExplicitFinish(_getState(), normalised, out string? warning))
        {
            _presentWarning(warning!);
            _invalidatePlotDateRow(PlotDateRow.Finish);
            return;
        }

        RibbonState previous = _getState();
        _setState(_getState() with
        {
            PlotFinishAuto = false,
            PlotFinishDate = normalised,
            EffectivePlotFinishDate = normalised,
        });

        if (!_persistPlotRange())
        {
            _setState(previous);
        }

        _invalidatePlotDateRow(PlotDateRow.Finish);
    }
}
