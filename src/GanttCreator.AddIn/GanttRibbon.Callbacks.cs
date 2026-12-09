using System.Globalization;
using ExcelDna.Integration.CustomUI;
using GanttCreator.Core;

namespace GanttCreator.AddIn;

public partial class GanttRibbon : ExcelRibbon
{
    private static void OnAddRowClick(
        IRibbonControl? control,
        CommandBoundary boundary,
        Action command,
        string fallbackCommandName,
        Action? onCompleted)
    {
        ArgumentNullException.ThrowIfNull(boundary);
        ArgumentNullException.ThrowIfNull(command);
        boundary.Run(() => ResolveCommandName(control, fallbackCommandName), command, fallbackCommandName);
        onCompleted?.Invoke();
    }

    /// <summary>
    /// Excel's getEnabled callback for the gated controls. A pure read of the
    /// state service's cached snapshot: fast, side-effect-free, and fail-open —
    /// an absent control or a control whose ID cannot be probed stays enabled
    /// (a permanently grey button is a worse failure than a briefly enabled
    /// one, and the command boundary still validates at execution time).
    /// </summary>
    /// <param name="control">The ribbon control Excel is asking about.</param>
    public bool GetEnabled(IRibbonControl control) => GetEnabled(control, RibbonStateService.Instance);

    /// <summary>
    /// Reports whether the last paste can still be undone. Unlike the shared truth table this
    /// reads the session, so it is fail-closed: no armed block on this chart means disabled.
    /// </summary>
    /// <param name="control">The ribbon control Excel is asking about.</param>
    /// <returns><see langword="true"/> while the armed ids belong to the active chart.</returns>
    public bool GetUndoPasteEnabled(IRibbonControl control) =>
        GetUndoPasteEnabled(
            TryReadControlId(control),
            RibbonStateService.Instance.IsPasteUndoAvailable());

    /// <summary>Reports whether the given control id may undo the armed paste.</summary>
    /// <param name="controlId">The control id, or <see langword="null"/>.</param>
    /// <param name="available">Whether the armed ids belong to the chart the user is looking at.</param>
    /// <returns><see langword="true"/> only for the Undo paste button with something to undo here.</returns>
    internal static bool GetUndoPasteEnabled(string? controlId, bool available) =>
        controlId == RibbonControlIds.UndoPaste && available;

    /// <summary>
    /// Reports whether the CHART lock toggle is pressed, which is the chart's lock state.
    /// </summary>
    /// <param name="control">The ribbon control Excel is asking about.</param>
    /// <returns><see langword="true"/> while the chart's shapes are locked.</returns>
    /// <remarks>
    /// The answer comes from the same <c>ProtectionPreferences</c> the
    /// protection port reads, so the button cannot disagree with what the sheet enforces. Exposed as a
    /// public method here because RibbonX resolves <c>getPressed</c> to a public callback on this class.
    /// </remarks>
    public bool GetToggleChartLockPressed(IRibbonControl control) =>
        RibbonStateService.GetToggleChartLockPressed(control);

    /// <summary>
    /// Reports whether the CELL lock toggle is pressed: <see langword="true"/> while the cells outside
    /// the visible table are read-only.
    /// </summary>
    /// <param name="control">The ribbon control Excel is asking about.</param>
    /// <returns><see langword="true"/> while those cells are locked.</returns>
    public bool GetToggleCellLockPressed(IRibbonControl control) =>
        RibbonStateService.GetToggleCellLockPressed(control);

    /// <summary>
    /// Reports whether the automatic-refresh toggle is pressed (R5.20): <see langword="true"/>
    /// while an edit or command may schedule the coalesced pass.
    /// </summary>
    /// <param name="control">The ribbon control Excel is asking about.</param>
    /// <returns><see langword="true"/> while the persisted switch is on.</returns>
    public bool GetToggleAutoRefreshPressed(IRibbonControl control) =>
        RibbonStateService.GetToggleAutoRefreshPressed(control);

    /// <summary>
    /// Reports the CHART lock toggle's label for its current state (R5.18f, owner ruling
    /// 2026-11-13): "Chart locked" while pressed, "Chart unlocked" while not.
    /// </summary>
    /// <param name="control">The ribbon control Excel is asking about.</param>
    /// <returns>The label for the current state.</returns>
    /// <remarks>
    /// Public because RibbonX resolves <c>getLabel</c> to a public callback on this class. The icon is
    /// deliberately unchanged: no open-padlock <c>imageMso</c> exists in the gallery and the idMso
    /// table, so the state is carried by the wording until embedded images are approved.
    /// </remarks>
    public string GetToggleChartLockLabel(IRibbonControl control) =>
        RibbonStateService.GetToggleChartLockLabel(control);

    /// <summary>
    /// Reports the CELL lock toggle's label for its current state (R5.18f), the parallel of
    /// <see cref="GetToggleChartLockLabel"/>.
    /// </summary>
    /// <param name="control">The ribbon control Excel is asking about.</param>
    /// <returns>The label for the current state.</returns>
    public string GetToggleCellLockLabel(IRibbonControl control) =>
        RibbonStateService.GetToggleCellLockLabel(control);

    /// <summary>
    /// Reports the automatic-refresh toggle's label for its current state (R5.20), the parallel of
    /// <see cref="GetToggleChartLockLabel"/>: "Auto refresh on" while pressed, "Auto refresh off"
    /// while not.
    /// </summary>
    /// <param name="control">The ribbon control Excel is asking about.</param>
    /// <returns>The label for the current state.</returns>
    public string GetToggleAutoRefreshLabel(IRibbonControl control) =>
        RibbonStateService.GetToggleAutoRefreshLabel(control);

    /// <summary>
    /// Reports the CHART lock toggle's picture for its current state (D1, D7).
    /// </summary>
    /// <param name="control">The Ribbon control.</param>
    /// <returns>The <c>IPictureDisp</c> the host displays, or null when the asset is missing.</returns>
    /// <remarks>
    /// This is the half of R5.18f that measurement had blocked. No open-padlock
    /// <c>imageMso</c> exists, but D7 makes every ribbon glyph a committed Lucide asset served
    /// through <c>getImage</c>, so the picture can follow the state exactly as the label does.
    /// </remarks>
    public object? GetToggleChartLockImage(IRibbonControl control) =>
        RibbonStateService.GetToggleChartLockImage(control);

    /// <summary>
    /// Reports the CELL lock toggle's picture for its current state, the parallel of
    /// <see cref="GetToggleChartLockImage"/>.
    /// </summary>
    /// <param name="control">The Ribbon control.</param>
    /// <returns>The picture the host displays, or null when the asset is missing.</returns>
    public object? GetToggleCellLockImage(IRibbonControl control) =>
        RibbonStateService.GetToggleCellLockImage(control);

    /// <summary>
    /// Serves the themed picture for one control: the single <c>getImage</c> callback the
    /// whole tab shares.
    /// </summary>
    /// <param name="control">The ribbon control whose id names the glyph.</param>
    /// <returns>The picture, or null when the control carries no glyph or the asset is missing.</returns>
    /// <remarks>
    /// <para>
    /// <b>One callback, not one per control.</b> RibbonX resolves <c>getImage</c> by name,
    /// so a control's own id selects its entry in <see cref="RibbonGlyphCatalog"/>; adding
    /// a glyph is a table entry and an asset, never a new method.
    /// </para>
    /// <para>
    /// <b>Null in, null out.</b> An unmapped id, or a glyph whose asset is missing,
    /// returns null — the state an image-less control is already in. Nothing on this path
    /// throws, because an exception raised inside a ribbon callback takes the ribbon down.
    /// </para>
    /// </remarks>
    public object? GetGlyph(IRibbonControl control) =>
        RibbonGlyphAssets.ForControl(control?.Id);

    /// <summary>
    /// Runs <see cref="GetGlyph(IRibbonControl)"/> against an injected resolver.
    /// </summary>
    /// <param name="control">The ribbon control, or null.</param>
    /// <param name="resolve">The resolver to call with the control id.</param>
    /// <returns>Whatever the resolver returns.</returns>
    /// <remarks>
    /// Internal so contract tests can prove the id routing without a live host.
    /// </remarks>
    internal static object? GetGlyph(IRibbonControl? control, Func<string?, object?> resolve)
    {
        ArgumentNullException.ThrowIfNull(resolve);
        return resolve(control?.Id);
    }

    /// <summary>
    /// Runs <see cref="GetEnabled(IRibbonControl)"/> against an injected state
    /// service. Internal so contract tests can verify the routing without the
    /// session singleton. Never throws.
    /// </summary>
    /// <param name="control">The ribbon control Excel is asking about, or null when unavailable.</param>
    /// <param name="stateService">The state service answering from its snapshot.</param>
    /// <returns>The control's enabled state.</returns>
    internal static bool GetEnabled(IRibbonControl? control, RibbonStateService stateService)
    {
        ArgumentNullException.ThrowIfNull(stateService);
        return RibbonGetter.Read(stateService, s => s.GetEnabled(control?.Id), true);
    }

    /// <summary>
    /// Excel's <c>getVisible</c> callback: whether the group is shown in the
    /// current mode (R5.16). Visibility is FAIL-CLOSED, unlike enablement: a
    /// probe failure hides the group rather than showing one that may not
    /// belong in the current mode.
    /// </summary>
    /// <param name="control">The ribbon control Excel is asking about.</param>
    /// <returns>The group's visibility.</returns>
    public bool GetVisible(IRibbonControl control) => GetVisible(control, RibbonStateService.Instance);

    /// <summary>
    /// Runs <see cref="GetVisible(IRibbonControl)"/> against an injected state
    /// service. Internal so contract tests can verify the routing without the
    /// session singleton. Never throws.
    /// </summary>
    /// <param name="control">The ribbon control Excel is asking about, or null when unavailable.</param>
    /// <param name="stateService">The state service answering from its snapshot.</param>
    /// <returns><see langword="true"/> when the group should be shown.</returns>
    internal static bool GetVisible(IRibbonControl? control, RibbonStateService stateService)
    {
        ArgumentNullException.ThrowIfNull(stateService);
        return RibbonGetter.Read(stateService, s => s.GetVisible(control?.Id), false);
    }

    /// <summary>
    /// Excel's getText callback for the start-date edit box. Returns the
    /// effective display date: the explicit date in explicit mode, the
    /// current month-snapped chart bound in automatic mode, or empty when
    /// neither is known. This is also the value the edit box reverts to when
    /// the user enters an unparseable date. Never throws.
    /// </summary>
    /// <param name="control">The ribbon control Excel is asking about.</param>
    public string GetPlotStartDate(IRibbonControl control) => GetPlotStartDate(control, RibbonStateService.Instance);

    /// <summary>
    /// Runs <see cref="GetPlotStartDate(IRibbonControl)"/> against an injected
    /// state service. Internal so contract tests can verify the routing
    /// without the session singleton. Never throws.
    /// </summary>
    /// <param name="control">The ribbon control Excel is asking about, or null when unavailable.</param>
    /// <param name="stateService">The state service answering from its snapshot.</param>
    /// <returns>The display start date, or empty when none.</returns>
    internal static string GetPlotStartDate(IRibbonControl? control, RibbonStateService stateService)
    {
        _ = control;
        ArgumentNullException.ThrowIfNull(stateService);
        return RibbonGetter.Read(stateService, s => s.GetPlotStartDate(), string.Empty);
    }

    /// <summary>
    /// Excel's getText callback for the finish-date edit box. Returns the
    /// effective display date: the explicit date in explicit mode, the
    /// current month-snapped chart bound in automatic mode, or empty when
    /// neither is known. This is also the value the edit box reverts to when
    /// the user enters an unparseable date. Never throws.
    /// </summary>
    /// <param name="control">The ribbon control Excel is asking about.</param>
    public string GetPlotFinishDate(IRibbonControl control) => GetPlotFinishDate(control, RibbonStateService.Instance);

    /// <summary>
    /// Runs <see cref="GetPlotFinishDate(IRibbonControl)"/> against an injected
    /// state service. Internal so contract tests can verify the routing
    /// without the session singleton. Never throws.
    /// </summary>
    /// <param name="control">The ribbon control Excel is asking about, or null when unavailable.</param>
    /// <param name="stateService">The state service answering from its snapshot.</param>
    /// <returns>The display finish date, or empty when none.</returns>
    internal static string GetPlotFinishDate(IRibbonControl? control, RibbonStateService stateService)
    {
        _ = control;
        ArgumentNullException.ThrowIfNull(stateService);
        return RibbonGetter.Read(stateService, s => s.GetPlotFinishDate(), string.Empty);
    }

    /// <summary>
    /// Excel's getEnabled callback for the start-date edit box. The edit box is
    /// enabled only while the AUTO checkbox is unchecked: when automatic mode
    /// is on the start derives from the data and the user cannot type a date.
    /// Never throws.
    /// </summary>
    /// <param name="control">The ribbon control Excel is asking about.</param>
    public bool GetPlotStartDateEnabled(IRibbonControl control) => GetPlotStartDateEnabled(control, RibbonStateService.Instance);

    /// <summary>
    /// Runs <see cref="GetPlotStartDateEnabled(IRibbonControl)"/> against an
    /// injected state service. Internal so contract tests can verify the
    /// routing without the session singleton. Never throws.
    /// </summary>
    /// <param name="control">The ribbon control Excel is asking about, or null when unavailable.</param>
    /// <param name="stateService">The state service answering from its snapshot.</param>
    /// <returns>True when the edit box should be enabled.</returns>
    internal static bool GetPlotStartDateEnabled(IRibbonControl? control, RibbonStateService stateService)
    {
        _ = control;
        ArgumentNullException.ThrowIfNull(stateService);
        return RibbonGetter.Read(stateService, s => s.GetEnabled(RibbonControlIds.PlotStartDate), true);
    }

    /// <summary>
    /// Excel's getEnabled callback for the finish-date edit box. The edit box is
    /// enabled only while the AUTO checkbox is unchecked: when automatic mode
    /// is on the finish derives from the data and the user cannot type a date.
    /// Never throws.
    /// </summary>
    /// <param name="control">The ribbon control Excel is asking about.</param>
    public bool GetPlotFinishDateEnabled(IRibbonControl control) => GetPlotFinishDateEnabled(control, RibbonStateService.Instance);

    /// <summary>
    /// Runs <see cref="GetPlotFinishDateEnabled(IRibbonControl)"/> against an
    /// injected state service. Internal so contract tests can verify the
    /// routing without the session singleton. Never throws.
    /// </summary>
    /// <param name="control">The ribbon control Excel is asking about, or null when unavailable.</param>
    /// <param name="stateService">The state service answering from its snapshot.</param>
    /// <returns>True when the edit box should be enabled.</returns>
    internal static bool GetPlotFinishDateEnabled(IRibbonControl? control, RibbonStateService stateService)
    {
        _ = control;
        ArgumentNullException.ThrowIfNull(stateService);
        return RibbonGetter.Read(stateService, s => s.GetEnabled(RibbonControlIds.PlotFinishDate), true);
    }

    /// <summary>
    /// Excel's getChecked callback for the start AUTO checkbox: checked when
    /// the start derives from the data. Never throws.
    /// </summary>
    /// <param name="control">The ribbon control Excel is asking about.</param>
    public bool GetPlotStartAuto(IRibbonControl control) => GetPlotStartAuto(control, RibbonStateService.Instance);

    /// <summary>
    /// Runs <see cref="GetPlotStartAuto(IRibbonControl)"/> against an injected
    /// state service. Internal so contract tests can verify the routing
    /// without the session singleton. Never throws.
    /// </summary>
    /// <param name="control">The ribbon control Excel is asking about, or null when unavailable.</param>
    /// <param name="stateService">The state service answering from its snapshot.</param>
    /// <returns>True when the start end is automatic.</returns>
    internal static bool GetPlotStartAuto(IRibbonControl? control, RibbonStateService stateService)
    {
        _ = control;
        // Fail open: a checked AUTO box matches the initial automatic state, so a
        // probe failure shows the safe default.
        return RibbonGetter.Read(stateService, service => service.IsPlotStartAuto(), true);
    }

    /// <summary>
    /// Excel's getChecked callback for the finish AUTO checkbox: checked when
    /// the finish derives from the data. Never throws.
    /// </summary>
    /// <param name="control">The ribbon control Excel is asking about.</param>
    public bool GetPlotFinishAuto(IRibbonControl control) => GetPlotFinishAuto(control, RibbonStateService.Instance);

    /// <summary>
    /// Runs <see cref="GetPlotFinishAuto(IRibbonControl)"/> against an injected
    /// state service. Internal so contract tests can verify the routing
    /// without the session singleton. Never throws.
    /// </summary>
    /// <param name="control">The ribbon control Excel is asking about, or null when unavailable.</param>
    /// <param name="stateService">The state service answering from its snapshot.</param>
    /// <returns>True when the finish end is automatic.</returns>
    internal static bool GetPlotFinishAuto(IRibbonControl? control, RibbonStateService stateService)
    {
        _ = control;
        ArgumentNullException.ThrowIfNull(stateService);
        return RibbonGetter.Read(stateService, s => s.IsPlotFinishAuto(), true);
    }

    /// <summary>
    /// Called when the user clicks the Plot-Area AUTO checkbox for the start end.
    /// Excel's checkbox onAction contract passes the pressed state, which this
    /// honours (fix plan ruling 2): the mode is set to what Excel reports,
    /// then persisted and the ribbon state refreshed. Never throws.
    /// </summary>
    /// <param name="control">The ribbon control that raised the event.</param>
    /// <param name="pressed">True when Excel reports the AUTO box checked.</param>
    public void OnPlotStartAutoClick(IRibbonControl control, bool pressed)
        => OnPlotStartAutoClick(control, pressed, RibbonStateService.Instance);

    /// <summary>
    /// Runs <see cref="OnPlotStartAutoClick(IRibbonControl, bool)"/> against an
    /// injected state service. Internal so contract tests can verify the
    /// routing without the session singleton. Never throws.
    /// </summary>
    /// <param name="control">The ribbon control, or null when unavailable.</param>
    /// <param name="pressed">True when Excel reports the AUTO box checked.</param>
    /// <param name="stateService">The state service receiving the setting.</param>
    internal static void OnPlotStartAutoClick(IRibbonControl? control, bool pressed, RibbonStateService stateService)
    {
        _ = control;
        ArgumentNullException.ThrowIfNull(stateService);
        stateService.SetPlotStartAuto(pressed);
    }

    /// <summary>
    /// Called when the user clicks the Plot-Area AUTO checkbox for the finish end.
    /// Excel's checkbox onAction contract passes the pressed state, which this
    /// honours (fix plan ruling 2): the mode is set to what Excel reports,
    /// then persisted and the ribbon state refreshed. Never throws.
    /// </summary>
    /// <param name="control">The ribbon control that raised the event.</param>
    /// <param name="pressed">True when Excel reports the AUTO box checked.</param>
    public void OnPlotFinishAutoClick(IRibbonControl control, bool pressed)
        => OnPlotFinishAutoClick(control, pressed, RibbonStateService.Instance);

    /// <summary>
    /// Runs <see cref="OnPlotFinishAutoClick(IRibbonControl, bool)"/> against an
    /// injected state service. Internal so contract tests can verify the
    /// routing without the session singleton. Never throws.
    /// </summary>
    /// <param name="control">The ribbon control, or null when unavailable.</param>
    /// <param name="pressed">True when Excel reports the AUTO box checked.</param>
    /// <param name="stateService">The state service receiving the setting.</param>
    internal static void OnPlotFinishAutoClick(IRibbonControl? control, bool pressed, RibbonStateService stateService)
    {
        _ = control;
        ArgumentNullException.ThrowIfNull(stateService);
        stateService.SetPlotFinishAuto(pressed);
    }

    /// <summary>
    /// Called when the user commits an edit to the start-date edit box.
    /// The new text is validated and persisted, then the ribbon state is
    /// refreshed. Never throws.
    /// </summary>
    /// <param name="control">The ribbon control that raised the event.</param>
    /// <param name="text">The edited text Excel passes on commit.</param>
    public void OnPlotStartDateChange(IRibbonControl control, string text)
        => OnPlotStartDateChange(control, text, RibbonStateService.Instance);

    /// <summary>
    /// Runs <see cref="OnPlotStartDateChange(IRibbonControl, string)"/> against an
    /// injected state service. Internal so contract tests can verify the
    /// routing without the session singleton. Never throws.
    /// </summary>
    /// <param name="control">The ribbon control, or null when unavailable.</param>
    /// <param name="text">The edited text Excel passes on commit, or null in tests.</param>
    /// <param name="stateService">The state service receiving the setting.</param>
    internal static void OnPlotStartDateChange(IRibbonControl? control, string? text, RibbonStateService stateService)
    {
        _ = control;
        ArgumentNullException.ThrowIfNull(stateService);
        stateService.SetPlotStartDate(text ?? string.Empty);
    }

    /// <summary>
    /// Called when the user commits an edit to the finish-date edit box.
    /// The new text is validated and persisted, then the ribbon state is
    /// refreshed. Never throws.
    /// </summary>
    /// <param name="control">The ribbon control that raised the event.</param>
    /// <param name="text">The edited text Excel passes on commit.</param>
    public void OnPlotFinishDateChange(IRibbonControl control, string text)
        => OnPlotFinishDateChange(control, text, RibbonStateService.Instance);

    /// <summary>
    /// Runs <see cref="OnPlotFinishDateChange(IRibbonControl, string)"/> against an
    /// injected state service. Internal so contract tests can verify the
    /// routing without the session singleton. Never throws.
    /// </summary>
    /// <param name="control">The ribbon control, or null when unavailable.</param>
    /// <param name="text">The edited text Excel passes on commit, or null in tests.</param>
    /// <param name="stateService">The state service receiving the setting.</param>
    internal static void OnPlotFinishDateChange(IRibbonControl? control, string? text, RibbonStateService stateService)
    {
        _ = control;
        ArgumentNullException.ThrowIfNull(stateService);
        stateService.SetPlotFinishDate(text ?? string.Empty);
    }

    /// <summary>
    /// Returns the index of the selected row in the plot time-scale dropdown.
    /// The Month scale owns two rows because the month band has two label
    /// forms, so the index is derived from the stored scale/format PAIR, not
    /// from the scale alone. Never throws.
    /// </summary>
    /// <param name="control">The ribbon control Excel is asking about.</param>
    public int GetTimeScale(IRibbonControl control) => GetTimeScale(control, RibbonStateService.Instance);

    /// <summary>
    /// Runs <see cref="GetTimeScale(IRibbonControl)"/> against an
    /// injected state service. Internal so contract tests can verify the
    /// routing without the session singleton. Never throws.
    /// </summary>
    /// <param name="control">The ribbon control, or null when unavailable.</param>
    /// <param name="stateService">The state service answering from its snapshot.</param>
    /// <returns>The zero-based index of the selected row.</returns>
    internal static int GetTimeScale(IRibbonControl? control, RibbonStateService stateService)
    {
        _ = control;
        ArgumentNullException.ThrowIfNull(stateService);
        // CA1031: the read composes two snapshot values through a private projection,
        // so the safe value is that projection's own default row rather than a
        // constant; the guard stays next to that reasoning.
#pragma warning disable CA1031
        try
        {
            return TimeScaleSelectionIndex(
                stateService.GetTimeScale(),
                stateService.GetPeriodLabelFormat());
        }
        catch
        {
            return TimeScaleSelectionIndex(GanttTimeScale.Month, GanttPeriodLabelFormat.MMM);
        }
#pragma warning restore CA1031
    }

    /// <summary>
    /// Called when the user picks a row from the plot time-scale dropdown.
    /// Excel's dropDown onAction contract passes the control, the selected item
    /// id, and the selected index; the id names a scale and, for the month
    /// band, a label form, and both are committed together then persisted. An
    /// unknown or incompatible id is refused by the parsers rather than
    /// defaulted, so a mistyped selection cannot silently redraw the period
    /// band with the wrong calendar unit or label. Never throws.
    /// </summary>
    /// <param name="control">The ribbon control that raised the event.</param>
    /// <param name="selectedId">
    /// The selected item id (Month-MM, Month-MMM, Quarter, or Week).
    /// </param>
    /// <param name="selectedIndex">The selected item index (unused; the id is authoritative).</param>
#pragma warning disable IDE0060 // The index is part of Excel's dropDown onAction contract; Excel always passes it.
    public void OnTimeScaleChange(IRibbonControl control, string selectedId, int selectedIndex)
        => OnTimeScaleChange(control, selectedId, RibbonStateService.Instance);
#pragma warning restore IDE0060

    /// <summary>
    /// Runs <see cref="OnTimeScaleChange(IRibbonControl, string, int)"/>
    /// against an injected state service. Internal so contract tests can verify
    /// the routing without the session singleton. Never throws.
    /// </summary>
    /// <param name="control">The ribbon control, or null when unavailable.</param>
    /// <param name="id">The selected item id, or null in tests.</param>
    /// <param name="stateService">The state service receiving the setting.</param>
    internal static void OnTimeScaleChange(IRibbonControl? control, string? id, RibbonStateService stateService)
    {
        _ = control;
        ArgumentNullException.ThrowIfNull(stateService);
        if (TryParseTimeScaleSelection(id, out GanttTimeScale scale, out GanttPeriodLabelFormat? format))
        {
            stateService.SetTimeScale(scale, format);
        }
    }

#pragma warning disable IDE0060 // The ribbon passes the control to every getter; these answer from shared state.

    /// <summary>Gets the duration split button's label: the chart's current mode (R5.25).</summary>
    /// <param name="control">The ribbon control.</param>
    /// <returns><c>Working days</c> or <c>Calendar days</c>.</returns>
    public string GetDurationModeLabel(IRibbonControl control) =>
        RibbonStateService.Instance.GetDurationMode() == GanttDurationMode.WorkingDays
            ? "Working days"
            : "Calendar days";

    /// <summary>Gets the calendar-day toggle's pressed state (R5.25).</summary>
    /// <param name="control">The ribbon control.</param>
    /// <returns><see langword="true"/> when calendar days is the active mode.</returns>
    public bool GetDurationCalendarPressed(IRibbonControl control) =>
        RibbonStateService.Instance.GetDurationMode() == GanttDurationMode.CalendarDays;

    /// <summary>Gets the working-day toggle's pressed state (R5.25).</summary>
    /// <param name="control">The ribbon control.</param>
    /// <returns><see langword="true"/> when working days is the active mode.</returns>
    public bool GetDurationWorkingPressed(IRibbonControl control) =>
        RibbonStateService.Instance.GetDurationMode() == GanttDurationMode.WorkingDays;

#pragma warning restore IDE0060

    /// <summary>
    /// The duration split button's primary: switch to the other mode (R5.25).
    /// </summary>
    /// <param name="control">The ribbon control.</param>
    public void OnDurationModePrimaryClick(IRibbonControl control) =>
        CommandBoundary.Instance.Run(
            () => ResolveCommandName(control, nameof(OnDurationModePrimaryClick)),
            () => RibbonStateService.Instance.SetDurationMode(
                RibbonStateService.Instance.GetDurationMode() == GanttDurationMode.WorkingDays
                    ? GanttDurationMode.CalendarDays
                    : GanttDurationMode.WorkingDays),
            nameof(OnDurationModePrimaryClick));

    /// <summary>One of the two mutually exclusive duration mode toggles (R5.25).</summary>
    /// <param name="control">The ribbon control, whose id names the mode.</param>
    /// <param name="pressed">The toggle's new pressed state.</param>
    public void OnDurationModeClick(IRibbonControl control, bool pressed) =>
        CommandBoundary.Instance.Run(
            () => ResolveCommandName(control, nameof(OnDurationModeClick)),
            () => OnDurationModeClick(control?.Id, pressed, RibbonStateService.Instance),
            nameof(OnDurationModeClick));

    /// <summary>
    /// Routes a duration mode toggle to the state service. Internal so contract tests can
    /// exercise the mapping without the session singleton. Never throws.
    /// </summary>
    /// <param name="controlId">The clicked control id, or null in tests.</param>
    /// <param name="pressed">The toggle's new pressed state.</param>
    /// <param name="stateService">The state service receiving the mode.</param>
    internal static void OnDurationModeClick(string? controlId, bool pressed, RibbonStateService stateService)
    {
        ArgumentNullException.ThrowIfNull(stateService);
        if (!pressed)
        {
            // A toggleButton in a menu is independent, not a radio member: Excel hands us
            // "unpressed" when the user clicks the mode that is already active. No mode changes
            // here, because the pair must always name exactly one mode, but the control has to be
            // repainted or it stays visibly off while the mode it names is still in force.
            stateService.RepaintDurationModeControls();
            return;
        }

        GanttDurationMode? mode = controlId switch
        {
            RibbonControlIds.DurationModeCalendar => GanttDurationMode.CalendarDays,
            RibbonControlIds.DurationModeWorking => GanttDurationMode.WorkingDays,
            _ => null,
        };

        stateService.SetDurationMode(mode);
    }

    /// <summary>Opens the Work day settings dialog (R5.25).</summary>
    /// <param name="control">The ribbon control.</param>
    public void OnWorkdaySettingsClick(IRibbonControl control) =>
        CommandBoundary.Instance.Run(
            () => ResolveCommandName(control, nameof(OnWorkdaySettingsClick)),
            () => RibbonStateService.Instance.ShowWorkdaySettingsDialog(),
            nameof(OnWorkdaySettingsClick));

    /// <summary>
    /// Maps the stored scale/format pair to the dropdown's selected index.
    /// This is the exact inverse of <see cref="TryParseTimeScaleSelection"/>
    /// plus the item order declared in Ribbon.xml; both directions are pinned
    /// by contract tests so the getter cannot drift from the document.
    /// </summary>
    private static int TimeScaleSelectionIndex(GanttTimeScale scale, GanttPeriodLabelFormat format) =>
        scale switch
        {
            GanttTimeScale.Month when format == GanttPeriodLabelFormat.MM => 0,
            GanttTimeScale.Month => 1,
            GanttTimeScale.Quarter => 2,
            GanttTimeScale.Week => 3,
            _ => 1,
        };

    /// <summary>
    /// Parses a dropdown item id into the scale and label format it selects.
    /// The id is the scale name, optionally suffixed with the label format
    /// after a hyphen (<c>Month-MM</c>, <c>Month-MMM</c>); a suffix-less id
    /// (<c>Quarter</c>, <c>Week</c>) names the scale only and leaves the format
    /// to the service's canonical rule. Both halves go through the closed Core
    /// parsers, and an incompatible suffix is REFUSED rather than coerced, so
    /// the stored pair is always one the dropdown could have produced. Never
    /// throws.
    /// </summary>
    /// <param name="id">The selected item id, or null in tests.</param>
    /// <param name="scale">The parsed scale when successful.</param>
    /// <param name="format">
    /// The explicitly named format, or null when the id names only the scale.
    /// </param>
    /// <returns><see langword="true"/> when the id names a valid selection.</returns>
    private static bool TryParseTimeScaleSelection(
        string? id,
        out GanttTimeScale scale,
        out GanttPeriodLabelFormat? format)
    {
        scale = default;
        format = null;

        if (string.IsNullOrEmpty(id))
        {
            return false;
        }

        int separator = id.IndexOf('-', StringComparison.Ordinal);
        if (!GanttChartSettings.TryParseTimeScale(
            separator < 0 ? id : id[..separator],
            out scale))
        {
            return false;
        }

        if (separator < 0)
        {
            return true;
        }

        if (!GanttChartSettings.TryParsePeriodLabelFormat(id[(separator + 1)..], out GanttPeriodLabelFormat parsed)
            || !GanttChartSettings.IsCompatible(scale, parsed))
        {
            return false;
        }

        format = parsed;
        return true;
    }

    /// <summary>
    /// Returns how many items the description-label dropdown offers. Excel's
    /// dynamic dropDown contract asks for this through getItemCount; the answer
    /// comes from the state service snapshot (the selected row's projected
    /// positions plus the leading Default item). Never throws.
    /// </summary>
    /// <param name="control">The ribbon control Excel is asking about.</param>
    public int GetDescriptionLabelCount(IRibbonControl control) =>
        GetDescriptionLabelCount(control, RibbonStateService.Instance);

    /// <summary>
    /// Runs <see cref="GetDescriptionLabelCount(IRibbonControl)"/> against an
    /// injected state service. Internal so contract tests can verify the
    /// routing without the session singleton. Never throws.
    /// </summary>
    /// <param name="control">The ribbon control, or null when unavailable.</param>
    /// <param name="stateService">The state service answering from its snapshot.</param>
    /// <returns>The item count; zero when no single row is selected.</returns>
    internal static int GetDescriptionLabelCount(IRibbonControl? control, RibbonStateService stateService)
    {
        _ = control;
        ArgumentNullException.ThrowIfNull(stateService);
        return RibbonGetter.Read(stateService, s => s.GetDescriptionLabelCount(), 0);
    }

    /// <summary>
    /// Returns the item ID at the given index for the description-label dropdown
    /// (<c>Default</c> at 0, otherwise the position name). Excel's dynamic
    /// dropDown contract asks for this through getItemID; the answer comes from
    /// the state service snapshot. Never throws.
    /// </summary>
    /// <param name="control">The ribbon control Excel is asking about.</param>
    /// <param name="index">The zero-based item index.</param>
    public string GetDescriptionLabelItemID(IRibbonControl control, int index) =>
        GetDescriptionLabelItemID(control, index, RibbonStateService.Instance);

    /// <summary>
    /// Runs <see cref="GetDescriptionLabelItemID(IRibbonControl, int)"/> against an
    /// injected state service. Internal so contract tests can verify the
    /// routing without the session singleton. Never throws.
    /// </summary>
    /// <param name="control">The ribbon control, or null when unavailable.</param>
    /// <param name="index">The zero-based item index.</param>
    /// <param name="stateService">The state service answering from its snapshot.</param>
    /// <returns>The item ID, or an empty string when the index is out of range.</returns>
    internal static string GetDescriptionLabelItemID(
        IRibbonControl? control,
        int index,
        RibbonStateService stateService)
    {
        _ = control;
        ArgumentNullException.ThrowIfNull(stateService);
        return RibbonGetter.Read(stateService, s => s.GetDescriptionLabelItemID(index), string.Empty);
    }

    /// <summary>
    /// Returns the user-facing item label at the given index for the
    /// description-label dropdown. Excel's dynamic dropDown contract asks for this
    /// through getItemLabel; the answer comes from the state service snapshot,
    /// so the enum name is never shown verbatim (R5.5 ruling 3). Never throws.
    /// </summary>
    /// <param name="control">The ribbon control Excel is asking about.</param>
    /// <param name="index">The zero-based item index.</param>
    public string GetDescriptionLabelItemLabel(IRibbonControl control, int index) =>
        GetDescriptionLabelItemLabel(control, index, RibbonStateService.Instance);

    /// <summary>
    /// Runs <see cref="GetDescriptionLabelItemLabel(IRibbonControl, int)"/> against
    /// an injected state service. Internal so contract tests can verify the
    /// routing without the session singleton. Never throws.
    /// </summary>
    /// <param name="control">The ribbon control, or null when unavailable.</param>
    /// <param name="index">The zero-based item index.</param>
    /// <param name="stateService">The state service answering from its snapshot.</param>
    /// <returns>The item label, or an empty string when the index is out of range.</returns>
    internal static string GetDescriptionLabelItemLabel(
        IRibbonControl? control,
        int index,
        RibbonStateService stateService)
    {
        _ = control;
        ArgumentNullException.ThrowIfNull(stateService);
        return RibbonGetter.Read(stateService, s => s.GetDescriptionLabelItemLabel(index), string.Empty);
    }

    /// <summary>
    /// Returns the label for one column menu row (R5.18h): <c>Type (shown)</c> or
    /// <c>Type (hidden)</c>. The row is a toggle, so the label states the CURRENT
    /// visibility rather than naming an action, which is also the only channel a screen
    /// reader has — a tick is silent. Never throws.
    /// </summary>
    /// <param name="control">The ribbon control whose id names the column.</param>
    public string GetColumnVisibilityLabel(IRibbonControl control) =>
        GetColumnVisibilityLabel(control, RibbonStateService.Instance);

    /// <summary>
    /// Runs <see cref="GetColumnVisibilityLabel(IRibbonControl)"/> against an injected
    /// state service. Internal so contract tests can verify the routing without the
    /// session singleton. Never throws.
    /// </summary>
    /// <param name="control">The ribbon control, or null when unavailable.</param>
    /// <param name="stateService">The state service answering from its snapshot.</param>
    /// <returns>The row label, or an empty string when the id names no offered column.</returns>
    internal static string GetColumnVisibilityLabel(
        IRibbonControl? control,
        RibbonStateService stateService)
    {
        ArgumentNullException.ThrowIfNull(stateService);
        return RibbonGetter.Read(stateService, s => s.GetColumnVisibilityLabel(control?.Id), string.Empty);
    }

    /// <summary>
    /// Returns the split button's primary label (R5.22, ADR-0065 D3): the ACTION the next
    /// press will take, because a split button has no pressed state. Never throws.
    /// </summary>
    /// <param name="control">The primary control Excel is asking about.</param>
    public string GetColumnVisibilityAllLabel(IRibbonControl control) =>
        GetColumnVisibilityAllLabel(control, RibbonStateService.Instance);

    /// <summary>
    /// Runs <see cref="GetColumnVisibilityAllLabel(IRibbonControl)"/> against an injected
    /// state service. Internal so contract tests can verify the routing without the session
    /// singleton. Never throws.
    /// </summary>
    /// <param name="control">The primary control, or null when unavailable.</param>
    /// <param name="stateService">The state service answering from its snapshot.</param>
    /// <returns><c>Hide all columns</c> or <c>Show all columns</c>.</returns>
    internal static string GetColumnVisibilityAllLabel(
        IRibbonControl? control,
        RibbonStateService stateService)
    {
        _ = control;
        ArgumentNullException.ThrowIfNull(stateService);
        return RibbonGetter.Read(stateService, s => s.GetColumnVisibilityAllLabel(), string.Empty);
    }

    /// <summary>
    /// Returns the image for one column menu row (R5.18h): the tick when that column is
    /// shown, the dash when it is hidden. Excel expects an <c>IPictureDisp</c>. Never
    /// throws.
    /// </summary>
    /// <param name="control">The ribbon control whose id names the column.</param>
    public object? GetColumnVisibilityImage(IRibbonControl control) =>
        GetColumnVisibilityImage(control, RibbonStateService.Instance);

    /// <summary>
    /// Runs <see cref="GetColumnVisibilityImage(IRibbonControl)"/> against an injected
    /// state service. Internal so contract tests can verify the routing without the
    /// session singleton. Never throws.
    /// </summary>
    /// <param name="control">The ribbon control, or null when unavailable.</param>
    /// <param name="stateService">The state service that answers from its snapshot.</param>
    /// <returns>The row's picture, or null when it cannot be produced.</returns>
    internal static object? GetColumnVisibilityImage(
        IRibbonControl? control,
        RibbonStateService stateService)
    {
        ArgumentNullException.ThrowIfNull(stateService);
        return RibbonGetter.Read(stateService, s => s.GetColumnVisibilityImage(control?.Id), null);
    }

    /// <summary>
    /// Toggles the column whose menu row was chosen (R5.18h). The row is a toggle, not a
    /// selection, so the same row both hides and shows; the control's id names the
    /// column, which is why a button's one-argument <c>onAction</c> is enough. Never
    /// throws.
    /// </summary>
    /// <param name="control">The ribbon control Excel is reporting.</param>
    public void OnColumnVisibilityToggle(IRibbonControl control) =>
        OnColumnVisibilityToggle(control, RibbonStateService.Instance);

    /// <summary>
    /// Runs <see cref="OnColumnVisibilityToggle(IRibbonControl)"/> against an injected
    /// state service. Internal so contract tests can verify the routing without the
    /// session singleton. Never throws.
    /// </summary>
    /// <param name="control">The ribbon control, or null when unavailable.</param>
    /// <param name="stateService">The state service that applies the toggle.</param>
    internal static void OnColumnVisibilityToggle(
        IRibbonControl? control,
        RibbonStateService stateService)
    {
        ArgumentNullException.ThrowIfNull(stateService);
        // CA1031: this is a mutating command, not a getter — the state service reports
        // its own refusals through the status bar — so the boundary degrades to no
        // change rather than to a value.
#pragma warning disable CA1031
        try
        {
            stateService.ToggleColumnVisibility(control?.Id);
        }
        catch
        {
            // A failed toggle must not propagate into Excel; the state service has
            // already reported its own refusals through the status bar.
        }
#pragma warning restore CA1031
    }

    /// <summary>
    /// Toggles the whole offered set from the split button's primary (R5.22, ADR-0065 D3):
    /// none hidden hides all six; any hidden shows all six. Never throws.
    /// </summary>
    /// <param name="control">The primary control Excel is reporting.</param>
    public void OnColumnVisibilityToggleAll(IRibbonControl control) =>
        OnColumnVisibilityToggleAll(control, RibbonStateService.Instance);

    /// <summary>
    /// Runs <see cref="OnColumnVisibilityToggleAll(IRibbonControl)"/> against an injected
    /// state service. Internal so contract tests can verify the routing without the session
    /// singleton. Never throws.
    /// </summary>
    /// <param name="control">The primary control, or null when unavailable.</param>
    /// <param name="stateService">The state service that applies the toggle.</param>
    internal static void OnColumnVisibilityToggleAll(
        IRibbonControl? control,
        RibbonStateService stateService)
    {
        _ = control;
        ArgumentNullException.ThrowIfNull(stateService);
        // CA1031: this is a mutating command, not a getter — the state service reports
        // its own refusals through the status bar — so the boundary degrades to no
        // change rather than to a value.
#pragma warning disable CA1031
        try
        {
            stateService.ToggleAllColumnVisibility();
        }
        catch
        {
            // A failed toggle must not propagate into Excel; the state service has
            // already reported its own refusals through the status bar.
        }
#pragma warning restore CA1031
    }

    /// <summary>
    /// Returns the selected index of the description-label dropdown. Excel's
    /// dynamic dropDown contract asks for this through
    /// getSelectedItemIndex; the answer comes from the state service snapshot,
    /// so the dropdown reflects the selected row's stored cell. Never throws.
    /// </summary>
    /// <param name="control">The ribbon control Excel is asking about.</param>
    public int GetDescriptionLabelSelectedIndex(IRibbonControl control) =>
        GetDescriptionLabelSelectedIndex(control, RibbonStateService.Instance);

    /// <summary>
    /// Runs <see cref="GetDescriptionLabelSelectedIndex(IRibbonControl)"/> against
    /// an injected state service. Internal so contract tests can verify the
    /// routing without the session singleton. Never throws.
    /// </summary>
    /// <param name="control">The ribbon control, or null when unavailable.</param>
    /// <param name="stateService">The state service answering from its snapshot.</param>
    /// <returns>The zero-based selected index; zero (Default) when unknown.</returns>
    internal static int GetDescriptionLabelSelectedIndex(
        IRibbonControl? control,
        RibbonStateService stateService)
    {
        _ = control;
        ArgumentNullException.ThrowIfNull(stateService);
        return RibbonGetter.Read(stateService, s => s.GetDescriptionLabelSelectedIndex(), 0);
    }

    /// <summary>
    /// Returns how many items the date-label dropdown offers. Excel's
    /// dynamic dropDown contract asks for this through getItemCount; the
    /// answer comes from the state service snapshot (the selected row's
    /// allowed date-label choices, which already include Auto). Never throws.
    /// </summary>
    /// <param name="control">The ribbon control Excel is asking about.</param>
    public int GetDateLabelCount(IRibbonControl control) =>
        GetDateLabelCount(control, RibbonStateService.Instance);

    /// <summary>
    /// Runs <see cref="GetDateLabelCount(IRibbonControl)"/> against an
    /// injected state service. Internal so contract tests can verify the
    /// routing without the session singleton. Never throws.
    /// </summary>
    /// <param name="control">The ribbon control, or null when unavailable.</param>
    /// <param name="stateService">The state service answering from its snapshot.</param>
    /// <returns>The item count; zero when no single row is selected.</returns>
    internal static int GetDateLabelCount(IRibbonControl? control, RibbonStateService stateService)
    {
        _ = control;
        ArgumentNullException.ThrowIfNull(stateService);
        return RibbonGetter.Read(stateService, s => s.GetDateLabelCount(), 0);
    }

    /// <summary>
    /// Returns the item ID at the given index for the date-label dropdown
    /// (the leading Auto choice carries the Default clear-ID; every other
    /// choice carries its enum name). Excel's dynamic dropDown contract asks
    /// for this through getItemID; the answer comes from the state service
    /// snapshot. Never throws.
    /// </summary>
    /// <param name="control">The ribbon control Excel is asking about.</param>
    /// <param name="index">The zero-based item index.</param>
    public string GetDateLabelItemID(IRibbonControl control, int index) =>
        GetDateLabelItemID(control, index, RibbonStateService.Instance);

    /// <summary>
    /// Runs <see cref="GetDateLabelItemID(IRibbonControl, int)"/> against
    /// an injected state service. Internal so contract tests can verify the
    /// routing without the session singleton. Never throws.
    /// </summary>
    /// <param name="control">The ribbon control, or null when unavailable.</param>
    /// <param name="index">The zero-based item index.</param>
    /// <param name="stateService">The state service answering from its snapshot.</param>
    /// <returns>The item ID, or an empty string when the index is out of range.</returns>
    internal static string GetDateLabelItemID(
        IRibbonControl? control,
        int index,
        RibbonStateService stateService)
    {
        _ = control;
        ArgumentNullException.ThrowIfNull(stateService);
        return RibbonGetter.Read(stateService, s => s.GetDateLabelItemID(index), string.Empty);
    }

    /// <summary>
    /// Returns the user-facing item label at the given index for the
    /// date-label dropdown. Excel's dynamic dropDown contract asks for this
    /// through getItemLabel; the answer comes from the state service
    /// snapshot, so the enum name is never shown verbatim. Never throws.
    /// </summary>
    /// <param name="control">The ribbon control Excel is asking about.</param>
    /// <param name="index">The zero-based item index.</param>
    public string GetDateLabelItemLabel(IRibbonControl control, int index) =>
        GetDateLabelItemLabel(control, index, RibbonStateService.Instance);

    /// <summary>
    /// Runs <see cref="GetDateLabelItemLabel(IRibbonControl, int)"/> against
    /// an injected state service. Internal so contract tests can verify the
    /// routing without the session singleton. Never throws.
    /// </summary>
    /// <param name="control">The ribbon control, or null when unavailable.</param>
    /// <param name="index">The zero-based item index.</param>
    /// <param name="stateService">The state service answering from its snapshot.</param>
    /// <returns>The item label, or an empty string when the index is out of range.</returns>
    internal static string GetDateLabelItemLabel(
        IRibbonControl? control,
        int index,
        RibbonStateService stateService)
    {
        _ = control;
        ArgumentNullException.ThrowIfNull(stateService);
        return RibbonGetter.Read(stateService, s => s.GetDateLabelItemLabel(index), string.Empty);
    }

    /// <summary>
    /// Returns the selected index of the date-label dropdown. Excel's
    /// dynamic dropDown contract asks for this through
    /// getSelectedItemIndex; the answer comes from the state service
    /// snapshot, so the dropdown reflects the selected row's stored cell.
    /// Never throws.
    /// </summary>
    /// <param name="control">The ribbon control Excel is asking about.</param>
    public int GetDateLabelSelectedIndex(IRibbonControl control) =>
        GetDateLabelSelectedIndex(control, RibbonStateService.Instance);

    /// <summary>
    /// Runs <see cref="GetDateLabelSelectedIndex(IRibbonControl)"/> against
    /// an injected state service. Internal so contract tests can verify the
    /// routing without the session singleton. Never throws.
    /// </summary>
    /// <param name="control">The ribbon control, or null when unavailable.</param>
    /// <param name="stateService">The state service answering from its snapshot.</param>
    /// <returns>The zero-based selected index; zero (Auto) when unknown.</returns>
    internal static int GetDateLabelSelectedIndex(
        IRibbonControl? control,
        RibbonStateService stateService)
    {
        _ = control;
        ArgumentNullException.ThrowIfNull(stateService);
        return RibbonGetter.Read(stateService, s => s.GetDateLabelSelectedIndex(), 0);
    }

    /// <summary>
    /// Handles a date-label dropdown selection change. Excel's
    /// dropDown onAction contract passes the control, the selected item
    /// id, and the selected index; the id is authoritative (it names the
    /// position, or <c>Default</c> to clear the cell) and the index is
    /// ignored, exactly as the description-label dropdown works. The
    /// state service parses the id and writes the selected row's
    /// date-label cell; an unknown id is refused rather than defaulted.
    /// Never throws.
    /// </summary>
    /// <param name="control">The ribbon control that raised the event.</param>
    /// <param name="selectedId">The selected item id, or null in tests.</param>
    /// <param name="selectedIndex">The selected item index (unused; the id is authoritative).</param>
#pragma warning disable IDE0060 // The index is part of Excel's dropDown onAction contract; Excel always passes it.
    public void OnDateLabelChange(IRibbonControl control, string selectedId, int selectedIndex)
        => OnDateLabelChange(control, selectedId, RibbonStateService.Instance);
#pragma warning restore IDE0060

    /// <summary>
    /// Runs <see cref="OnDateLabelChange(IRibbonControl, string, int)"/>
    /// against an injected state service. Internal so contract tests can
    /// verify the routing without the session singleton. Never throws.
    /// </summary>
    /// <param name="control">The ribbon control, or null when unavailable.</param>
    /// <param name="id">The selected item id, or null in tests.</param>
    /// <param name="stateService">The state service applying the selection.</param>
    internal static void OnDateLabelChange(
        IRibbonControl? control,
        string? id,
        RibbonStateService stateService)
    {
        _ = control;
        ArgumentNullException.ThrowIfNull(stateService);
        // CA1031: this is a mutating command, not a getter — the state service applies
        // the setting through its own ports and presents its own refusals — so the
        // boundary degrades to no change rather than to a value.
#pragma warning disable CA1031
        try
        {
            stateService.SetDateLabelPosition(id);
        }
        catch
        {
            // Intentionally empty: the command owns its own refusals and
            // presents them; a failure here degrades to no change.
        }
#pragma warning restore CA1031
    }

    /// <summary>
    /// Returns the index of the current plot margin preset. The ribbon
    /// dropdown asks for this through getSelectedItemIndex; the answer
    /// comes from the state service snapshot. Never throws.
    /// </summary>
    /// <param name="control">The ribbon control Excel is asking about.</param>
    public int GetMargin(IRibbonControl control) => GetMargin(control, RibbonStateService.Instance);

    /// <summary>
    /// Runs <see cref="GetMargin(IRibbonControl)"/> against an
    /// injected state service. Internal so contract tests can verify the
    /// routing without the session singleton. Never throws.
    /// </summary>
    /// <param name="control">The ribbon control, or null when unavailable.</param>
    /// <param name="stateService">The state service answering from its snapshot.</param>
    /// <returns>The zero-based index of the current margin preset.</returns>
    internal static int GetMargin(IRibbonControl? control, RibbonStateService stateService)
    {
        _ = control;
        // The dropdown can only report an index its items contain, so a probe
        // failure falls back to the default margin preset.
        return RibbonGetter.Read(
            stateService,
            service => (int)service.GetMargin(),
            (int)GanttPlotMargins.Default);
    }

    /// <summary>
    /// Called when the user picks a plot margin from the ribbon
    /// dropdown. Excel's dropDown onAction contract passes the control, the
    /// selected item id, and the selected index; the margin is set from the
    /// id, then persisted. An unknown id is refused by the service rather
    /// than defaulted. Never throws.
    /// </summary>
    /// <param name="control">The ribbon control that raised the event.</param>
    /// <param name="id">The selected item id (Narrow, Normal, Wide, or Custom).</param>
    /// <param name="selectedIndex">The selected item index (unused; the id is authoritative).</param>
#pragma warning disable IDE0060 // The index is part of Excel's dropDown onAction contract; Excel always passes it.
    public void OnMarginChange(IRibbonControl control, string id, int selectedIndex)
        => OnMarginChange(control, id, RibbonStateService.Instance);
#pragma warning restore IDE0060

    /// <summary>
    /// Runs <see cref="OnMarginChange(IRibbonControl, string, int)"/>
    /// against an injected state service. Internal so contract tests can
    /// verify the routing without the session singleton. Never throws.
    /// </summary>
    /// <param name="control">The ribbon control, or null when unavailable.</param>
    /// <param name="id">The selected item id, or null in tests.</param>
    /// <param name="stateService">The state service receiving the setting.</param>
    internal static void OnMarginChange(IRibbonControl? control, string? id, RibbonStateService stateService)
    {
        _ = control;
        ArgumentNullException.ThrowIfNull(stateService);
        if (!GanttPlotMargins.TryParse(id, out GanttPlotMargin margin))
        {
            return;
        }

        // R5.27 increment 3: Custom is no longer an immediate mode switch. It opens
        // the Page setup form on the Margin section with the Custom row selected, so
        // the item does what it says; the custom value has one editor (the form).
        if (margin == GanttPlotMargin.Custom)
        {
            _ = stateService.ShowPageSetupDialog(PageSetupSection.Margin, selectCustom: true);
            return;
        }

        stateService.SetMargin(margin);
    }

    /// <summary>
    /// Called when the user picks a description-label position from the ribbon dropdown.
    /// Excel's dropDown onAction contract passes the control, the selected item
    /// id, and the selected index; the id is authoritative (it names the
    /// position, or <c>Default</c> to clear the cell) and the index is ignored,
    /// exactly as the time-scale and margin dropdowns work. The command writes
    /// the selected row's <c>LabelPosition</c> cell; an unknown id is refused
    /// rather than defaulted. Never throws.
    /// </summary>
    /// <param name="control">The ribbon control that raised the event.</param>
    /// <param name="selectedId">The selected item id, or null in tests.</param>
    /// <param name="selectedIndex">The selected item index (unused; the id is authoritative).</param>
#pragma warning disable IDE0060 // The index is part of Excel's dropDown onAction contract; Excel always passes it.
    public void OnDescriptionLabelChange(IRibbonControl control, string selectedId, int selectedIndex)
        => OnDescriptionLabelChange(control, selectedId, RibbonStateService.Instance);
#pragma warning restore IDE0060

    /// <summary>
    /// Runs <see cref="OnDescriptionLabelChange(IRibbonControl, string, int)"/>
    /// against an injected state service. Internal so contract tests can verify
    /// the routing without the session singleton. Never throws.
    /// </summary>
    /// <param name="control">The ribbon control, or null when unavailable.</param>
    /// <param name="id">The selected item id, or null in tests.</param>
    /// <param name="stateService">The state service applying the setting.</param>
    internal static void OnDescriptionLabelChange(
        IRibbonControl? control,
        string? id,
        RibbonStateService stateService)
    {
        _ = control;
        ArgumentNullException.ThrowIfNull(stateService);
        // CA1031: this is a mutating command, not a getter — the state service applies
        // the setting through its own ports and presents its own refusals — so the
        // boundary degrades to no change rather than to a value.
#pragma warning disable CA1031
        try
        {
            stateService.SetDescriptionLabelPosition(id);
        }
        catch
        {
            // Intentionally empty: the command owns its own refusals and
            // presents them; a failure here degrades to no change.
        }
#pragma warning restore CA1031
    }

    /// <summary>
    /// Returns how many items the custom-style dropdown offers (R5.6a): the
    /// user-created style keys from the state service snapshot. Excel's
    /// dynamic dropDown contract asks for this through getItemCount. Never
    /// throws.
    /// </summary>
    /// <param name="control">The ribbon control Excel is asking about.</param>
    public int GetCustomStyleCount(IRibbonControl control) =>
        GetCustomStyleCount(control, RibbonStateService.Instance);

    /// <summary>
    /// Runs <see cref="GetCustomStyleCount(IRibbonControl)"/> against an
    /// injected state service. Internal so contract tests can verify the
    /// routing without the session singleton. Never throws.
    /// </summary>
    /// <param name="control">The ribbon control, or null when unavailable.</param>
    /// <param name="stateService">The state service answering from its snapshot.</param>
    /// <returns>The item count; zero when no single style-key row is selected.</returns>
    internal static int GetCustomStyleCount(IRibbonControl? control, RibbonStateService stateService)
    {
        _ = control;
        ArgumentNullException.ThrowIfNull(stateService);
        return RibbonGetter.Read(stateService, s => s.GetCustomStyleCount(), 0);
    }

    /// <summary>
    /// Returns the item ID at the given index for the custom-style dropdown
    /// (the style key itself). Excel's dynamic dropDown contract asks for
    /// this through getItemID. Never throws.
    /// </summary>
    /// <param name="control">The ribbon control Excel is asking about.</param>
    /// <param name="index">The zero-based item index.</param>
    public string GetCustomStyleItemID(IRibbonControl control, int index) =>
        GetCustomStyleItemID(control, index, RibbonStateService.Instance);

    /// <summary>
    /// Runs <see cref="GetCustomStyleItemID(IRibbonControl, int)"/> against an
    /// injected state service. Internal so contract tests can verify the
    /// routing without the session singleton. Never throws.
    /// </summary>
    /// <param name="control">The ribbon control, or null when unavailable.</param>
    /// <param name="index">The zero-based item index.</param>
    /// <param name="stateService">The state service answering from its snapshot.</param>
    /// <returns>The item ID, or an empty string when the index is out of range.</returns>
    internal static string GetCustomStyleItemID(
        IRibbonControl? control,
        int index,
        RibbonStateService stateService)
    {
        _ = control;
        ArgumentNullException.ThrowIfNull(stateService);
        return RibbonGetter.Read(stateService, s => s.GetCustomStyleItemID(index), string.Empty);
    }

    /// <summary>
    /// Returns the user-facing item label at the given index for the
    /// custom-style dropdown (the style key, shown verbatim). Excel's
    /// dynamic dropDown contract asks for this through getItemLabel. Never
    /// throws.
    /// </summary>
    /// <param name="control">The ribbon control Excel is asking about.</param>
    /// <param name="index">The zero-based item index.</param>
    public string GetCustomStyleItemLabel(IRibbonControl control, int index) =>
        GetCustomStyleItemLabel(control, index, RibbonStateService.Instance);

    /// <summary>
    /// Runs <see cref="GetCustomStyleItemLabel(IRibbonControl, int)"/> against
    /// an injected state service. Internal so contract tests can verify the
    /// routing without the session singleton. Never throws.
    /// </summary>
    /// <param name="control">The ribbon control, or null when unavailable.</param>
    /// <param name="index">The zero-based item index.</param>
    /// <param name="stateService">The state service answering from its snapshot.</param>
    /// <returns>The item label, or an empty string when the index is out of range.</returns>
    internal static string GetCustomStyleItemLabel(
        IRibbonControl? control,
        int index,
        RibbonStateService stateService)
    {
        _ = control;
        ArgumentNullException.ThrowIfNull(stateService);
        return RibbonGetter.Read(stateService, s => s.GetCustomStyleItemLabel(index), string.Empty);
    }

    /// <summary>
    /// Returns the selected index of the custom-style dropdown. Excel's
    /// dynamic dropDown contract asks for this through
    /// getSelectedItemIndex; the answer comes from the state service
    /// snapshot, so the dropdown reflects the selected row's stored cell.
    /// Never throws.
    /// </summary>
    /// <param name="control">The ribbon control Excel is asking about.</param>
    public int GetCustomStyleSelectedIndex(IRibbonControl control) =>
        GetCustomStyleSelectedIndex(control, RibbonStateService.Instance);

    /// <summary>
    /// Runs <see cref="GetCustomStyleSelectedIndex(IRibbonControl)"/> against
    /// an injected state service. Internal so contract tests can verify the
    /// routing without the session singleton. Never throws.
    /// </summary>
    /// <param name="control">The ribbon control, or null when unavailable.</param>
    /// <param name="stateService">The state service answering from its snapshot.</param>
    /// <returns>The zero-based selected index; 0 when no custom style is assigned
    /// or the service cannot answer.</returns>
    internal static int GetCustomStyleSelectedIndex(
        IRibbonControl? control,
        RibbonStateService stateService)
    {
        _ = control;
        ArgumentNullException.ThrowIfNull(stateService);
        return RibbonGetter.Read(stateService, s => s.GetCustomStyleSelectedIndex(), 0);
    }

    /// <summary>
    /// Called when the user picks a custom style (R5.6a). The item ID is the
    /// style key; an unknown key is refused by the command at execution
    /// rather than defaulted. Never throws.
    /// </summary>
    /// <param name="control">The ribbon control that raised the event.</param>
    /// <param name="selectedId">The selected item id (the style key), or null in tests.</param>
    /// <param name="selectedIndex">The selected item index (unused; the id is authoritative).</param>
#pragma warning disable IDE0060 // The index is part of Excel's dropDown onAction contract; Excel always passes it.
    public void OnCustomStyleChange(IRibbonControl control, string selectedId, int selectedIndex)
        => OnCustomStyleChange(control, selectedId, RibbonStateService.Instance);
#pragma warning restore IDE0060

    /// <summary>
    /// Runs <see cref="OnCustomStyleChange(IRibbonControl, string, int)"/>
    /// against an injected state service. Internal so contract tests can verify
    /// the routing without the session singleton. Never throws.
    /// </summary>
    /// <param name="control">The ribbon control, or null when unavailable.</param>
    /// <param name="id">The selected item id (the style key), or null in tests.</param>
    /// <param name="stateService">The state service applying the setting.</param>
    internal static void OnCustomStyleChange(
        IRibbonControl? control,
        string? id,
        RibbonStateService stateService)
    {
        _ = control;
        ArgumentNullException.ThrowIfNull(stateService);
        // CA1031: this is a mutating command, not a getter — the state service applies
        // the setting through its own ports and presents its own refusals — so the
        // boundary degrades to no change rather than to a value.
#pragma warning disable CA1031
        try
        {
            stateService.SetCustomStyleKey(id);
        }
        catch
        {
            // Intentionally empty: the command owns its own refusals and
            // presents them; a failure here degrades to no change.
        }
#pragma warning restore CA1031
    }

    /// <summary>
    /// Picks a page-size or page-margin row from a split's menu (R5.27 increment 3). The
    /// row's id is the durable preset key, so the choice needs no index and no second
    /// table; <c>Custom size...</c> and <c>Custom margin...</c> route to the existing
    /// handlers, which open the Page setup form on the matching section.
    /// </summary>
    /// <param name="control">The menu row that raised the event.</param>
    public void OnPresetRowPick(IRibbonControl control)
        => OnPresetRowPick(control, RibbonStateService.Instance);

    /// <summary>
    /// Runs <see cref="OnPresetRowPick(IRibbonControl)"/> against an injected state
    /// service. Internal so contract tests can verify the routing without the session
    /// singleton.
    /// </summary>
    /// <param name="control">The menu row, or null when unavailable.</param>
    /// <param name="stateService">The state service receiving the setting.</param>
    internal static void OnPresetRowPick(IRibbonControl? control, RibbonStateService stateService)
    {
        ArgumentNullException.ThrowIfNull(stateService);
        string? id = control?.Id;
        if (string.IsNullOrEmpty(id))
        {
            return;
        }

        if (RibbonControlIds.SizePresetRowIds.Contains(id, StringComparer.Ordinal)
            || id == RibbonControlIds.SizeCustomItem)
        {
            OnSizeChange(control, id, stateService);
            return;
        }

        OnMarginChange(control, id, stateService);
    }

    /// <summary>
    /// Projects one custom-style menu row's label (R5.27 increment 3). Row <c>sty1</c> is
    /// the <c>None</c> clear item; the rest follow the chart's style registry. Never throws.
    /// </summary>
    /// <param name="control">The menu row Excel is asking about.</param>
    /// <returns>The style key, or an empty string past the registry count.</returns>
    public string GetCustomStyleRowLabel(IRibbonControl control)
        => GetCustomStyleRowLabel(control, RibbonStateService.Instance);

    /// <summary>
    /// Runs <see cref="GetCustomStyleRowLabel(IRibbonControl)"/> against an injected state
    /// service. Internal so contract tests can verify the projection without the session
    /// singleton. Never throws.
    /// </summary>
    /// <param name="control">The menu row, or null when unavailable.</param>
    /// <param name="stateService">The state service answering from its snapshot.</param>
    /// <returns>The projected label.</returns>
    internal static string GetCustomStyleRowLabel(IRibbonControl? control, RibbonStateService stateService)
    {
        ArgumentNullException.ThrowIfNull(stateService);
        int index = CustomStyleRowIndex(control);
        return index < 0
            ? string.Empty
            : RibbonGetter.Read(
                stateService,
                s => index < s.GetCustomStyleCount() ? s.GetCustomStyleItemLabel(index) : string.Empty,
                string.Empty);
    }

    /// <summary>
    /// Hides a custom-style row that has no style to name (R5.27 increment 3, revised by
    /// R5.28 increment 5 under ruling D2). Row 1 (index 0) is always visible whenever the
    /// chart arm is live, because it carries the <c>None</c> clear action and the
    /// zero-style empty state; rows 2-20 are visible only while the user-created list has
    /// an entry at that index. The rule reads <c>CustomStyleOptions</c>, never the
    /// <c>None</c>-inclusive count. Never throws.
    /// </summary>
    /// <param name="control">The menu row Excel is asking about.</param>
    /// <returns>False past the registry count or while the chart arm is not live.</returns>
    public bool GetCustomStyleRowVisible(IRibbonControl control)
        => GetCustomStyleRowVisible(control, RibbonStateService.Instance);

    /// <summary>
    /// Runs <see cref="GetCustomStyleRowVisible(IRibbonControl)"/> against an injected
    /// state service. Internal so contract tests can verify the rule. Never throws.
    /// </summary>
    /// <param name="control">The menu row, or null when unavailable.</param>
    /// <param name="stateService">The state service answering from its snapshot.</param>
    /// <returns>Whether the row should be offered.</returns>
    internal static bool GetCustomStyleRowVisible(IRibbonControl? control, RibbonStateService stateService)
    {
        ArgumentNullException.ThrowIfNull(stateService);
        int index = CustomStyleRowIndex(control);
        return index switch
        {
            < 0 => false,
            0 => RibbonGetter.Read(stateService, s => s.IsCustomStyleListVisible(), false),
            _ => RibbonGetter.Read(
                stateService,
                s => s.HasUserCustomStyles() && index <= s.GetUserCustomStyleCount(),
                false),
        };
    }

    /// <summary>
    /// Enables a visible custom-style row only when the row can actually assign a style:
    /// one style-key row is selected, at least one user-created style exists, and the row
    /// index is inside the registry. This is the single availability predicate plus the
    /// index bound, so a stale or hidden row can never offer a dead choice (R5.28
    /// increment 5, ruling D2). Never throws.
    /// </summary>
    /// <param name="control">The menu row Excel is asking about.</param>
    /// <returns>Whether the row should be enabled.</returns>
    public bool GetCustomStyleRowEnabled(IRibbonControl control)
        => GetCustomStyleRowEnabled(control, RibbonStateService.Instance);

    /// <summary>
    /// Runs <see cref="GetCustomStyleRowEnabled(IRibbonControl)"/> against an injected
    /// state service. Internal so contract tests can verify the rule. Never throws.
    /// </summary>
    /// <param name="control">The menu row, or null when unavailable.</param>
    /// <param name="stateService">The state service answering from its snapshot.</param>
    /// <returns>Whether the row should be enabled.</returns>
    internal static bool GetCustomStyleRowEnabled(IRibbonControl? control, RibbonStateService stateService)
    {
        ArgumentNullException.ThrowIfNull(stateService);
        int index = CustomStyleRowIndex(control);
        return index >= 0
            && RibbonGetter.Read(
                stateService,
                s => s.IsCustomStyleMenuAvailable() && index <= s.GetUserCustomStyleCount(),
                false);
    }

    /// <summary>
    /// Reports whether a custom-style menu row carries the style the active row uses
    /// (R5.29 increment A). It reads the existing selected-index projection and nothing
    /// else, so the checkmark cannot disagree with the retired dropdown; row 1 is pressed
    /// for a blank, built-in or deleted key, and no row is pressed when the selection is
    /// not one style-bearing body row or the active style is past the twenty-row bank.
    /// Never throws.
    /// </summary>
    /// <param name="control">The menu row Excel is asking about.</param>
    /// <returns>True only for the one row that names the active row's style.</returns>
    public bool GetCustomStyleRowPressed(IRibbonControl control)
        => GetCustomStyleRowPressed(control, RibbonStateService.Instance);

    /// <summary>
    /// Runs <see cref="GetCustomStyleRowPressed(IRibbonControl)"/> against an injected
    /// state service. Internal so contract tests can verify the projection without the
    /// session singleton. Never throws.
    /// </summary>
    /// <param name="control">The menu row, or null when unavailable.</param>
    /// <param name="stateService">The state service answering from its snapshot.</param>
    /// <returns>Whether the row should render pressed.</returns>
    internal static bool GetCustomStyleRowPressed(IRibbonControl? control, RibbonStateService stateService)
    {
        ArgumentNullException.ThrowIfNull(stateService);
        int index = CustomStyleRowIndex(control);
        return index >= 0
            && RibbonGetter.Read(
                stateService,
                s => s.IsCustomStyleMenuAvailable() && index == s.GetCustomStyleSelectedIndex(),
                false);
    }

    /// <summary>
    /// Assigns the style a custom-style menu row names (R5.27 increment 3). It re-checks
    /// the availability and the index at execution time, so a stale row cannot assign a
    /// style the ribbon no longer offers. R5.29 increment A: the row is a toggleButton now,
    /// and the reported state is ignored — clicking the already-pressed row still assigns
    /// its style rather than clearing the cell.
    /// </summary>
    /// <param name="control">The menu row that raised the event.</param>
    /// <param name="pressed">The state the toggle reports; ignored by design.</param>
    public void OnCustomStyleRowPick(IRibbonControl control, bool pressed)
        => OnCustomStyleRowPick(control, pressed, RibbonStateService.Instance);

    /// <summary>
    /// Runs <see cref="OnCustomStyleRowPick(IRibbonControl, bool)"/> against an injected
    /// state service. Internal so contract tests can verify the routing without the session
    /// singleton.
    /// </summary>
    /// <param name="control">The menu row, or null when unavailable.</param>
    /// <param name="pressed">The state the toggle reports; ignored by design.</param>
    /// <param name="stateService">The state service applying the setting.</param>
    internal static void OnCustomStyleRowPick(
        IRibbonControl? control,
        bool pressed,
        RibbonStateService stateService)
    {
        _ = pressed;
        ArgumentNullException.ThrowIfNull(stateService);
        int index = CustomStyleRowIndex(control);
        if (index < 0)
        {
            return;
        }

        (bool available, int count) = RibbonGetter.Read(
            stateService,
            s => (s.IsCustomStyleMenuAvailable(), s.GetCustomStyleCount()),
            (false, 0));
        if (!available || index >= count)
        {
            return;
        }

        string id = RibbonGetter.Read(stateService, s => s.GetCustomStyleItemID(index), string.Empty);
        if (!string.IsNullOrEmpty(id))
        {
            stateService.SetCustomStyleKey(id);
        }
    }

    /// <summary>Maps a <c>styN</c> row id to its zero-based registry index, or -1.</summary>
    /// <param name="control">The menu row, or null when unavailable.</param>
    /// <returns>The zero-based index, or -1 when the id is not a style row.</returns>
    private static int CustomStyleRowIndex(IRibbonControl? control)
    {
        string? id = control?.Id;
        bool isRow = id is not null
            && id.StartsWith(RibbonControlIds.CustomStyleRowPrefix, StringComparison.Ordinal);
        return isRow
            && int.TryParse(
                id.AsSpan(RibbonControlIds.CustomStyleRowPrefix.Length),
                NumberStyles.None,
                CultureInfo.InvariantCulture,
                out int row)
            && row >= 1
            && row <= RibbonControlIds.CustomStyleRowCount
                ? row - 1
                : -1;
    }

    /// <summary>
    /// Returns the margin caption the ribbon shows on the split primary (R5.27
    /// increment 3). It projects the stored preset and, for <c>Custom</c>, the stored
    /// centimetre value, so the value the retired edit box showed stays visible at no
    /// extra control cost. Never throws.
    /// </summary>
    /// <param name="control">The ribbon control Excel is asking about.</param>
    /// <returns>For example <c>Normal (1.78 cm)</c> or <c>Custom (1.50 cm)</c>.</returns>
    public string GetMarginCaptionLabel(IRibbonControl control) =>
        GetMarginCaptionLabel(control, RibbonStateService.Instance);

    /// <summary>
    /// Runs <see cref="GetMarginCaptionLabel(IRibbonControl)"/> against an injected
    /// state service. Internal so contract tests can verify the routing without the
    /// session singleton. Never throws.
    /// </summary>
    /// <param name="control">The ribbon control, or null when unavailable.</param>
    /// <param name="stateService">The state service answering from its snapshot.</param>
    /// <returns>The margin caption.</returns>
    internal static string GetMarginCaptionLabel(IRibbonControl? control, RibbonStateService stateService)
    {
        _ = control;
        ArgumentNullException.ThrowIfNull(stateService);
        return RibbonGetter.Read(
            stateService,
            s => FormatMarginCaption(s.GetMargin(), s.GetMarginCm()),
            "Margin");
    }

    /// <summary>
    /// Formats one margin caption. The custom value is resolved through
    /// <see cref="GanttPlotMargins.MarginPt"/> so a corrupt stored value is clamped
    /// exactly as the render would clamp it, and the fixed presets use
    /// <see cref="GanttPlotMargins.PresetCm"/>.
    /// </summary>
    /// <param name="margin">The stored margin preset.</param>
    /// <param name="customCm">The stored custom centimetre value.</param>
    /// <returns>The caption text.</returns>
    private static string FormatMarginCaption(GanttPlotMargin margin, double customCm)
    {
        double cm = margin == GanttPlotMargin.Custom
            ? GanttPlotMargins.MarginPt(margin, customCm) / (10.0 * SizePresets.PointsPerMillimetre)
            : GanttPlotMargins.PresetCm(margin);
        return string.Create(
            CultureInfo.InvariantCulture,
            $"{margin} ({cm:0.00} cm)");
    }

    /// <summary>
    /// The margin dropdown's enable gate. Disabled unless the shared chart gate is
    /// satisfied, and disabled while the size is Custom, where a page margin has no
    /// meaning (R8.9, ADR-0072). Never throws.
    /// </summary>
    /// <param name="control">The ribbon control Excel is asking about.</param>
    /// <returns>False with no ready chart and false while the size is Custom.</returns>
    public bool GetMarginEnabled(IRibbonControl control) => GetMarginEnabled(control, RibbonStateService.Instance);

    /// <summary>Runs <see cref="GetMarginEnabled(IRibbonControl)"/> against an injected state service.</summary>
    internal static bool GetMarginEnabled(IRibbonControl? control, RibbonStateService stateService)
    {
        _ = control;
        ArgumentNullException.ThrowIfNull(stateService);
        return RibbonGetter.Read(
            stateService,
            s => s.GetEnabled(RibbonControlIds.MarginSplit) && !s.IsCustomSize(),
            false);
    }


    /// <summary>
    /// The plot width readout (R5.27 increment 3). The width is an output, so it is a
    /// read-only projection with no editable capability; the custom width is edited in
    /// the Page setup form. Never throws.
    /// </summary>
    /// <param name="control">The ribbon control Excel is asking about.</param>
    /// <returns><c>W 29.70 cm</c>, or <c>W</c> while no preset is known.</returns>
    public string GetPlotWidthLabel(IRibbonControl control) =>
        GetPlotWidthLabel(control, RibbonStateService.Instance);

    /// <summary>
    /// Runs <see cref="GetPlotWidthLabel(IRibbonControl)"/> against an injected state
    /// service. Internal so contract tests can verify the routing without the session
    /// singleton. Never throws.
    /// </summary>
    /// <param name="control">The ribbon control, or null when unavailable.</param>
    /// <param name="stateService">The state service answering from its snapshot.</param>
    /// <returns>The formatted width readout.</returns>
    internal static string GetPlotWidthLabel(IRibbonControl? control, RibbonStateService stateService) =>
        FormatDimension("W", GetPageWidthCm(control, stateService), "cm");

    /// <summary>
    /// The plot height readout (R5.16a). Never throws.
    /// </summary>
    /// <param name="control">The ribbon control Excel is asking about.</param>
    /// <returns><c>H 24.00 cm</c>, or <c>H</c> while the height is unknown.</returns>
    public string GetPlotHeightLabel(IRibbonControl control) =>
        GetPlotHeightLabel(control, RibbonStateService.Instance);

    /// <summary>
    /// Runs <see cref="GetPlotHeightLabel(IRibbonControl)"/> against an injected
    /// state service. Internal so contract tests can verify the routing without
    /// the session singleton. Never throws.
    /// </summary>
    /// <param name="control">The ribbon control, or null when unavailable.</param>
    /// <param name="stateService">The state service answering from its snapshot.</param>
    /// <returns>The formatted height readout.</returns>
    internal static string GetPlotHeightLabel(IRibbonControl? control, RibbonStateService stateService) =>
        FormatDimension("H", GetPageHeightCm(control, stateService), "cm");

    /// <summary>
    /// Formats one plot dimension readout. An unknown dimension renders the bare
    /// prefix rather than a misleading zero.
    /// </summary>
    /// <param name="prefix">The dimension letter.</param>
    /// <param name="value">The formatted value, or empty when unknown.</param>
    /// <param name="unit">The unit suffix, for example <c>cm</c>.</param>
    /// <returns>The readout text.</returns>
    private static string FormatDimension(string prefix, string value, string unit) =>
        string.IsNullOrWhiteSpace(value) ? prefix : prefix + " " + value + " " + unit;

    /// <summary>Reads the live composition width in centimetres for the readout.</summary>
    internal static string GetPageWidthCm(IRibbonControl? control, RibbonStateService stateService)
    {
        _ = control;
        ArgumentNullException.ThrowIfNull(stateService);
        return RibbonGetter.Read(stateService, s => s.GetPageWidthCm(), string.Empty);
    }

    /// <summary>Reads the measured live plot height in centimetres for the readout.</summary>
    internal static string GetPageHeightCm(IRibbonControl? control, RibbonStateService stateService)
    {
        _ = control;
        ArgumentNullException.ThrowIfNull(stateService);
        return RibbonGetter.Read(stateService, s => s.GetPageHeightCm(), string.Empty);
    }

    /// <summary>
    /// Returns the current plot width in points. The ribbon edit box
    /// asks for this through getText; the answer is the measured panel
    /// grid width, so the displayed figure and the rendered plot cannot
    /// drift. Never throws.
    /// </summary>
    /// <param name="control">The ribbon control Excel is asking about.</param>
    public string GetPlotWidth(IRibbonControl control) => GetPlotWidth(control, RibbonStateService.Instance);

    /// <summary>
    /// Runs <see cref="GetPlotWidth(IRibbonControl)"/> against an
    /// injected state service. Internal so contract tests can verify the
    /// routing without the session singleton. Never throws.
    /// </summary>
    /// <param name="control">The ribbon control, or null when unavailable.</param>
    /// <param name="stateService">The state service answering from its snapshot.</param>
    /// <returns>The plot width in points, formatted with the invariant culture.</returns>
    internal static string GetPlotWidth(IRibbonControl? control, RibbonStateService stateService)
    {
        _ = control;
        ArgumentNullException.ThrowIfNull(stateService);
        return RibbonGetter.Read(stateService, s => s.GetPlotWidth(), string.Empty);
    }

    /// <summary>
    /// Returns the current plot height in points. The ribbon edit box
    /// asks for this through getText; the answer comes from the state
    /// service snapshot. Never throws.
    /// </summary>
    /// <param name="control">The ribbon control Excel is asking about.</param>
    public string GetPlotHeight(IRibbonControl control) => GetPlotHeight(control, RibbonStateService.Instance);

    /// <summary>
    /// Runs <see cref="GetPlotHeight(IRibbonControl)"/> against an
    /// injected state service. Internal so contract tests can verify the
    /// routing without the session singleton. Never throws.
    /// </summary>
    /// <param name="control">The ribbon control, or null when unavailable.</param>
    /// <param name="stateService">The state service answering from its snapshot.</param>
    /// <returns>The plot height in points, formatted with the invariant culture.</returns>
    internal static string GetPlotHeight(IRibbonControl? control, RibbonStateService stateService)
    {
        _ = control;
        ArgumentNullException.ThrowIfNull(stateService);
        return RibbonGetter.Read(stateService, s => s.GetPlotHeight(), string.Empty);
    }

    /// <summary>
    /// Called when the user picks an output size from the Size dropdown
    /// (R5.16a). The item id is the durable <see cref="SizePreset"/> key, so
    /// the four former preset buttons all route through this one handler. The
    /// preset is set, then persisted, exactly as the buttons did.
    /// </summary>
    /// <param name="control">The ribbon control that raised the event.</param>
    /// <param name="selectedId">The id of the chosen item: the preset key.</param>
    /// <param name="selectedIndex">The chosen item's zero-based index.</param>
    /// <remarks>
    /// The three-argument shape is Excel's <c>dropDown.onAction</c> contract, and
    /// it must be exact: a two-argument overload was rejected live on 2026-11-13
    /// with "Callback signature mismatch: OnSizeChange". The preset comes from
    /// <paramref name="selectedId"/>, never from <paramref name="control"/>.Id,
    /// which is the dropdown's own id.
    /// </remarks>
    public void OnSizeChange(IRibbonControl control, string selectedId, int selectedIndex)
    {
        _ = selectedIndex;
        OnSizeChange(control, selectedId, RibbonStateService.Instance);
    }

    /// <summary>
    /// Returns the size caption the ribbon shows while the menu is closed (R5.27
    /// increment 3). It projects the stored preset's display name, so no second label
    /// table is authored. Never throws.
    /// </summary>
    /// <param name="control">The ribbon control Excel is asking about.</param>
    /// <returns>For example <c>A4 (landscape)</c> or <c>Custom</c>.</returns>
    public string GetSizeCaptionLabel(IRibbonControl control) =>
        GetSizeCaptionLabel(control, RibbonStateService.Instance);

    /// <summary>
    /// Runs <see cref="GetSizeCaptionLabel(IRibbonControl)"/> against an injected state
    /// service. Internal so contract tests can verify the routing without the session
    /// singleton. Never throws.
    /// </summary>
    /// <param name="control">The ribbon control, or null when unavailable.</param>
    /// <param name="stateService">The state service answering from its snapshot.</param>
    /// <returns>The size caption.</returns>
    internal static string GetSizeCaptionLabel(IRibbonControl? control, RibbonStateService stateService)
    {
        _ = control;
        ArgumentNullException.ThrowIfNull(stateService);
        return RibbonGetter.Read(
            stateService,
            s => s.GetPreset()?.DisplayName ?? SizePresets.Default.DisplayName,
            "Size");
    }

    private const string _pagePortraitGlyph = "page-portrait";
    private const string _pageLandscapeGlyph = "page-landscape";
    private const string _slide16x9Glyph = "slide-16x9";
    private const string _slide4x3Glyph = "slide-4x3";
    private const string _scalingGlyph = "scaling";

    /// <summary>
    /// Excel's <c>getImage</c> callback for the Size split primary (R5.27 icon refinement
    /// increment 3). The face follows the stored preset, so the picture and the caption
    /// cannot disagree. Never throws.
    /// </summary>
    /// <param name="control">The ribbon control Excel is asking about.</param>
    /// <returns>The 32 px picture, or null when the asset is unavailable.</returns>
    /// <remarks>
    /// <c>getImage</c> is not a legal attribute on <c>splitButton</c>; it belongs on the
    /// primary <c>button</c>, which is the control Excel asks about. The callback is
    /// re-queried on the same invalidation that already refreshes the caption, so a preset
    /// pick repaints the face without reopening the form.
    /// </remarks>
    public object? GetSizeImage(IRibbonControl control) =>
        GetSizeImage(control, RibbonStateService.Instance);

    /// <summary>
    /// Runs <see cref="GetSizeImage(IRibbonControl)"/> against an injected state service.
    /// Internal so contract tests can verify the routing without the session singleton.
    /// Never throws.
    /// </summary>
    /// <param name="control">The ribbon control, or null when unavailable.</param>
    /// <param name="stateService">The state service answering from its snapshot.</param>
    /// <returns>The 32 px picture, or null when the asset is unavailable.</returns>
    internal static object? GetSizeImage(IRibbonControl? control, RibbonStateService stateService) =>
        GetSizeImage(control, stateService, slug => RibbonGlyphAssets.ForState(slug, 32));

    /// <summary>
    /// Runs <see cref="GetSizeImage(IRibbonControl?, RibbonStateService)"/> against an
    /// injected resolver, mirroring <see cref="GetGlyph(IRibbonControl?, Func{string?, object?})"/>
    /// while taking a non-null slug, because <see cref="SizeGlyphSlug"/> is total.
    /// Internal so tests can observe the chosen slug without decoding a picture.
    /// </summary>
    /// <param name="control">The ribbon control, or null.</param>
    /// <param name="stateService">The state service answering from its snapshot.</param>
    /// <param name="resolve">The resolver to call with the preset's slug.</param>
    /// <returns>Whatever the resolver returns.</returns>
    internal static object? GetSizeImage(
        IRibbonControl? control,
        RibbonStateService stateService,
        Func<string, object?> resolve)
    {
        _ = control;
        ArgumentNullException.ThrowIfNull(stateService);
        ArgumentNullException.ThrowIfNull(resolve);
        SizePreset? preset = RibbonGetter.Read(
            stateService,
            s => s.GetPreset(),
            null);
        return resolve(SizeGlyphSlug(preset));
    }

    /// <summary>
    /// Maps a stored preset to its 32 px glyph slug (R5.27 icon refinement increment 3,
    /// owner ruling D6). The four fixed presets each carry their own orientation glyph;
    /// Custom reuses <c>scaling</c>; null and unknown presets fall back to the caption's
    /// own default, A4 portrait.
    /// </summary>
    /// <param name="preset">The stored preset, or null when none is known.</param>
    /// <returns>The asset slug, never null or empty.</returns>
    internal static string SizeGlyphSlug(SizePreset? preset)
    {
        if (preset is not null)
        {
            if (string.Equals(preset.Key, SizePresets.A4Landscape.Key, StringComparison.Ordinal))
            {
                return _pageLandscapeGlyph;
            }

            if (string.Equals(preset.Key, SizePresets.Presentation16x9.Key, StringComparison.Ordinal))
            {
                return _slide16x9Glyph;
            }

            if (string.Equals(preset.Key, SizePresets.Presentation4x3.Key, StringComparison.Ordinal))
            {
                return _slide4x3Glyph;
            }

            if (string.Equals(preset.Key, SizePresets.CustomKey, StringComparison.Ordinal))
            {
                return _scalingGlyph;
            }
        }

        return _pagePortraitGlyph;
    }

    /// <summary>
    /// Runs the Size handler against an injected state service. Internal so
    /// contract tests can verify the routing without the session singleton.
    /// Never throws.
    /// </summary>
    /// <param name="control">The ribbon control, or null when unavailable.</param>
    /// <param name="selectedId">The id of the chosen item: the preset key.</param>
    /// <param name="stateService">The state service receiving the setting.</param>
    internal static void OnSizeChange(
        IRibbonControl? control,
        string? selectedId,
        RibbonStateService stateService)
    {
        _ = control;
        ArgumentNullException.ThrowIfNull(stateService);
        // Custom is a mode, not a catalogue preset: it is resolved from the stored
        // width. Its item id is SizeCustom, not the durable Custom key, because RibbonX
        // ids are global and the margin dropdown already owns "Custom". Every other id
        // is a fixed preset and an unknown id is refused, never defaulted.
        // R5.27 increment 3: Custom opens the Page setup form on the Size section with
        // the Custom row selected; the width prefill is the width the user is looking
        // at, which is the behaviour SetCustomSizeMode provided.
        if (string.Equals(selectedId, RibbonControlIds.SizeCustomItem, StringComparison.Ordinal))
        {
            _ = stateService.ShowPageSetupDialog(PageSetupSection.Size, selectCustom: true);
            return;
        }

        SizePreset? preset = SizePresets.ByKey(selectedId);
        if (preset is not null)
        {
            stateService.SetPreset(preset);
        }
    }

    /// <summary>
    /// Called when the user clicks either chart-page split primary (R5.27 increment 3).
    /// One 1-argument handler serves both, because both primaries are <c>button</c>s and
    /// the control id names the section; each primary's label is the current value.
    /// </summary>
    /// <param name="control">The ribbon control that raised the event.</param>
    /// <remarks>
    /// The handler delegates to <see cref="RibbonStateService.ShowPageSetupDialog(PageSetupSection, bool)"/>,
    /// which opens the modal Page setup form on the named section. The form is the only
    /// writer: OK performs one <c>ApplyPageSetup</c>, Cancel mutates nothing, and a
    /// refused write restores the stored snapshot. The 1-argument shape is Excel's
    /// <c>button.onAction</c> contract, pinned by <c>RibbonCallbackSignatureTests</c>.
    /// Never throws.
    /// </remarks>
    public void OnPageSetupClick(IRibbonControl control)
        => OnPageSetupClick(control, RibbonStateService.Instance);

    /// <summary>
    /// Runs <see cref="OnPageSetupClick(IRibbonControl)"/> against an injected state
    /// service. Internal so contract tests can verify the routing without the session
    /// singleton. Never throws.
    /// </summary>
    /// <param name="control">The ribbon control, or null when unavailable.</param>
    /// <param name="stateService">The state service receiving the setting.</param>
    internal static void OnPageSetupClick(IRibbonControl? control, RibbonStateService stateService)
    {
        ArgumentNullException.ThrowIfNull(stateService);
        PageSetupSection section = string.Equals(
            control?.Id,
            RibbonControlIds.MarginSetup,
            StringComparison.Ordinal)
            ? PageSetupSection.Margin
            : PageSetupSection.Size;
        _ = stateService.ShowPageSetupDialog(section);
    }

    /// <summary>
    /// Called when the user clicks the Theme settings button. Opens the
    /// theme settings dialog and applies edits if confirmed. Never throws.
    /// </summary>
    /// <param name="control">The ribbon control that raised the event.</param>
    public void OnThemeSettingsClick(IRibbonControl control)
        => OnThemeSettingsClick(control, RibbonStateService.Instance, NotifyRibbonStateChanged);

    /// <summary>
    /// Runs <see cref="OnThemeSettingsClick(IRibbonControl)"/> against an
    /// injected state service. Internal so contract tests can verify the
    /// routing without the session singleton. Never throws.
    /// </summary>
    /// <param name="control">The ribbon control, or null when unavailable.</param>
    /// <param name="stateService">The state service running the command.</param>
    /// <param name="onCompleted">
    /// The post-command state hook. The Theme settings dialog can create a
    /// custom style, and the ribbon's custom-style dropdown projects its
    /// items from the workbook's style registry, so the ribbon state must be
    /// re-captured and invalidated after the write. Without this hook the
    /// dropdown kept the list it had before the dialog opened, and a style
    /// the user had just created never appeared in it.
    /// </param>
    /// <param name="refresh">
    /// The chart refresh that follows the write. A seam so a contract test
    /// can drive the command without a live Excel host.
    /// </param>
    internal static void OnThemeSettingsClick(
        IRibbonControl? control,
        RibbonStateService stateService,
        Action? onCompleted = null,
        Action? refresh = null)
    {
        _ = control;
        ArgumentNullException.ThrowIfNull(stateService);
        if (stateService.ShowThemeSettingsDialog())
        {
            (refresh ?? RunRefreshSheet)();
            onCompleted?.Invoke();
        }
    }

    /// <summary>
    /// Called when the user clicks the Chart title button. Opens the
    /// chart-title dialog and applies edits if confirmed. Never throws.
    /// </summary>
    /// <param name="control">The ribbon control that raised the event.</param>
    public void OnChartTitleClick(IRibbonControl control)
        => OnChartTitleClick(control, RibbonStateService.Instance, NotifyRibbonStateChanged);

    /// <summary>
    /// Runs <see cref="OnChartTitleClick(IRibbonControl)"/> against an
    /// injected state service. Internal so contract tests can verify the
    /// routing without the session singleton. Never throws.
    /// </summary>
    /// <param name="control">The ribbon control, or null when unavailable.</param>
    /// <param name="stateService">The state service running the command.</param>
    /// <param name="onCompleted">
    /// The post-command state hook. The chart title is a setting the ribbon
    /// reads, so the state must be re-captured after the write — the same
    /// contract every other ribbon command follows.
    /// </param>
    /// <param name="refresh">
    /// The chart refresh that follows the write. A seam so a contract test
    /// can drive the command without a live Excel host.
    /// </param>
    internal static void OnChartTitleClick(
        IRibbonControl? control,
        RibbonStateService stateService,
        Action? onCompleted = null,
        Action? refresh = null)
    {
        _ = control;
        ArgumentNullException.ThrowIfNull(stateService);
        if (stateService.ShowChartTitleDialog())
        {
            (refresh ?? RunRefreshSheet)();
            onCompleted?.Invoke();
        }
    }

    /// <summary>
    /// Called when the user clicks the start-date calendar button (R5.1a). Opens
    /// the picker and commits a picked date through the same setter the edit box
    /// uses. Never throws.
    /// </summary>
    /// <param name="control">The ribbon control that raised the event.</param>
    public void OnPlotStartCalendarClick(IRibbonControl control)
        => OnPlotStartCalendarClick(control, RibbonStateService.Instance);

    /// <summary>
    /// Runs <see cref="OnPlotStartCalendarClick(IRibbonControl)"/> against an
    /// injected state service. Internal so contract tests can verify the routing
    /// without the session singleton. Never throws.
    /// </summary>
    /// <param name="control">The ribbon control, or null when unavailable.</param>
    /// <param name="stateService">The state service running the command.</param>
    internal static void OnPlotStartCalendarClick(IRibbonControl? control, RibbonStateService stateService)
    {
        _ = control;
        ArgumentNullException.ThrowIfNull(stateService);
        stateService.PickPlotStartDate();
    }

    /// <summary>
    /// Called when the user clicks the finish-date calendar button (R5.1a). The
    /// symmetric counterpart of <see cref="OnPlotStartCalendarClick(IRibbonControl)"/>.
    /// Never throws.
    /// </summary>
    /// <param name="control">The ribbon control that raised the event.</param>
    public void OnPlotFinishCalendarClick(IRibbonControl control)
        => OnPlotFinishCalendarClick(control, RibbonStateService.Instance);

    /// <summary>
    /// Runs <see cref="OnPlotFinishCalendarClick(IRibbonControl)"/> against an
    /// injected state service. Internal so contract tests can verify the routing
    /// without the session singleton. Never throws.
    /// </summary>
    /// <param name="control">The ribbon control, or null when unavailable.</param>
    /// <param name="stateService">The state service running the command.</param>
    internal static void OnPlotFinishCalendarClick(IRibbonControl? control, RibbonStateService stateService)
    {
        _ = control;
        ArgumentNullException.ThrowIfNull(stateService);
        stateService.PickPlotFinishDate();
    }

    /// <summary>
    /// The selected index of the Size dropdown (R5.16a). The item list mirrors
    /// <see cref="SizePresets.All"/>, so the index is a projection of the stored
    /// preset rather than a second list. Never throws.
    /// </summary>
    /// <param name="control">The ribbon control Excel is asking about.</param>
    /// <returns>The zero-based index of the current preset; the first item when none is stored.</returns>
    /// <remarks>
    /// Never returns a negative index. Excel's <c>getSelectedItemIndex</c> has no
    /// "nothing selected" state and rejects a negative value in the live host
    /// with "The callback function GetSize ... returned an invalid value", which
    /// is what a blank sheet produced on 2026-11-13. A workbook that names no
    /// preset reports the first item, the same paper the add-in defaults to, and
    /// the index is clamped to the catalogue so a preset added to Core without a
    /// matching ribbon item cannot report an out-of-range index.
    /// </remarks>
    public int GetSize(IRibbonControl control) => GetSize(control, RibbonStateService.Instance);

    /// <summary>
    /// Runs <see cref="GetSize(IRibbonControl)"/> against an injected state
    /// service. Internal so contract tests can verify the routing without the
    /// session singleton. Never throws.
    /// </summary>
    /// <param name="control">The ribbon control, or null when unavailable.</param>
    /// <param name="stateService">The state service answering from its snapshot.</param>
    /// <returns>A valid zero-based index into the dropdown's items; never negative.</returns>
    internal static int GetSize(IRibbonControl? control, RibbonStateService stateService)
    {
        _ = control;
        ArgumentNullException.ThrowIfNull(stateService);
        int customIndex = SizePresets.All.Count;
        int lastIndex = customIndex - 1;
        if (lastIndex < 0)
        {
            // No catalogue at all: the dropdown has no items, so there is
            // nothing to select and nothing Excel can validate.
            return 0;
        }

        // CA1031: the read is a multi-statement index search with an early return,
        // not one state-service read, so RibbonGetter.Read cannot express it; a probe
        // failure degrades to index zero, which the dropdown's items always contain.
#pragma warning disable CA1031
        try
        {
            SizePreset? current = stateService.GetPreset();
            if (current is null)
            {
                return 0;
            }

            if (SizePresets.IsCustom(current))
            {
                return customIndex;
            }

            for (int index = 0; index < SizePresets.All.Count; index++)
            {
                if (string.Equals(SizePresets.All[index].Key, current.Key, StringComparison.Ordinal))
                {
                    return Math.Min(index, customIndex);
                }
            }

            return 0;
        }
        catch
        {
            return 0;
        }
#pragma warning restore CA1031
    }

    /// <summary>
    /// The post-command ribbon-state hook (work item R1.5 decision D3): every
    /// command run through the ribbon's boundary ends with one refresh and
    /// invalidation. Never throws.
    /// </summary>
    private static void NotifyRibbonStateChanged() => RibbonStateService.Instance.Refresh();
    /// <param name="control">The ribbon control, or null when unavailable.</param>
    /// <returns>The command name used in log records and the force-failure hook.</returns>
    internal static string ResolveCommandName(IRibbonControl? control)
        => ResolveCommandName(control, nameof(OnDiagnosticsClick));

    /// <summary>
    /// Resolves the stable command name for a Ribbon callback: the control's
    /// ID when available, otherwise <paramref name="fallbackCommandName"/>.
    /// </summary>
    /// <param name="control">The ribbon control, or null when unavailable.</param>
    /// <param name="fallbackCommandName">The name used when the ID cannot be probed.</param>
    /// <returns>The command name used in log records and the force-failure hook.</returns>
    internal static string ResolveCommandName(IRibbonControl? control, string fallbackCommandName)
    {
        string? id = control?.Id;
        return string.IsNullOrWhiteSpace(id) ? fallbackCommandName : id;
    }
}
