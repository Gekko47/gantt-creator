using GanttCreator.Core;

namespace GanttCreator.Office;

/// <summary>
/// Supplies the fact that the add-in owns the protection currently applied to a Gantt chart
/// worksheet (ADR-0055, keyed per chart by ADR-0078 D7).
/// </summary>
/// <remarks>
/// The guard cannot discover this for itself: Excel reports <c>ProtectContents</c> for any
/// protection and does not say who applied it, and it does not report
/// <c>UserInterfaceOnly</c> at all. Ownership is therefore configured, from the
/// <c>ProtectGanttSheet</c> setting the refresh has already read.
/// </remarks>
public interface IProtectionOwnershipSource
{
    /// <summary>
    /// Gets whether the protection on the default chart's worksheet is the add-in's own.
    /// </summary>
    bool AddInOwnsProtection { get; }

    /// <summary>
    /// Gets whether the add-in owns the protection on one worksheet.
    /// </summary>
    /// <param name="sheetName">The worksheet name the guard is about to write, or null.</param>
    /// <returns><see langword="true"/> when the add-in applied that sheet's protection.</returns>
    /// <remarks>
    /// <b>Why a sheet name, and why this may default.</b> The guard already holds the worksheet and
    /// needs one fact, not a workbook walk, so the sheet's own name is the identity it can supply
    /// (ADR-0055 forbids adding a step to the refresh). A source that knows one chart answers
    /// <see cref="AddInOwnsProtection"/> for every sheet — exactly its old behaviour — so every
    /// existing implementation and test fake keeps compiling and behaving as before. The shared
    /// source overrides it with per-chart memory; the default can only ever authorise what the single
    /// flag already authorised, which is the safe direction.
    /// </remarks>
    bool IsOwnedFor(string? sheetName) => AddInOwnsProtection;

    /// <summary>
    /// Gets whether the add-in owns the protection on one chart's worksheet.
    /// </summary>
    /// <param name="chart">The chart the caller is about to write.</param>
    /// <returns><see langword="true"/> when the add-in applied that chart's protection.</returns>
    /// <remarks>
    /// <b>Why a chart, when a sheet name was enough.</b> A worksheet name is cosmetic: renaming the sheet
    /// left the name-keyed memory pointing at a name no sheet has, so the add-in refused its own protection
    /// — and a different sheet that later took the old name inherited an authorisation it was never granted.
    /// The chart's id is the identity arming already uses, so the two now agree. The default defers to the
    /// name for implementations that know no charts; it authorises nothing the flag did not already.
    /// </remarks>
    bool IsOwnedFor(GanttChartRef chart)
    {
        ArgumentNullException.ThrowIfNull(chart);
        return IsOwnedFor(chart.SheetName);
    }
}

/// <summary>
/// The in-memory ownership memory the add-in sets when it reads the configuration.
/// </summary>
/// <remarks>
/// <para>
/// <b>This exists so the guard adds no host call to the refresh.</b> The refresh reads the
/// configuration once, at step 2, and then hands the answer here; the guard reads a field when it
/// is asked, so authorising its own protection costs nothing measurable. Making the guard read the
/// configuration itself would put a second config read inside every command and every refresh,
/// which is precisely the step ADR-0055 forbids.
/// </para>
/// <para>
/// It is empty until something sets it, so every caller that constructs a guard without an
/// ownership source keeps today's behaviour exactly: a protected sheet refuses.
/// </para>
/// </remarks>
public sealed class ProtectionOwnershipSource : IProtectionOwnershipSource
{
    private readonly Lock _gate = new();

    /// <summary>
    /// The sheet names whose protection this session applied. In memory only. The member is named
    /// for the fact it holds rather than for the collection it resembles: the architecture
    /// discovery treats <c>Sheets.Add(</c>, <c>Names.Add(</c> and <c>ListObjects.Add(</c> as
    /// workbook mutations, and this set is none of those.
    /// </summary>
    /// <remarks>
    /// Kept beside <see cref="_ownedProtectionCharts"/> for the legacy name-based question only. The id
    /// set is authoritative; this one cannot survive a rename and must not be used to authorise.
    /// </remarks>
    private readonly HashSet<string> _ownedProtectionOn = new(StringComparer.OrdinalIgnoreCase);

    /// <summary>
    /// The chart ids whose protection this session applied — the authoritative fact (ADR-0078 D7).
    /// </summary>
    /// <remarks>
    /// Arming is keyed by <see cref="GanttChartId"/>, so ownership keyed the same way cannot disagree with
    /// it, and a sheet rename cannot orphan it. The default chart shares one id across every un-identified
    /// first chart, so it keeps <see cref="_defaultChartOwned"/> as well.
    /// </remarks>
    private readonly HashSet<GanttChartId> _ownedProtectionCharts = [];

    private volatile bool _defaultChartOwned;

    /// <summary>
    /// The Excel session's ownership memory, used by every guard constructed without an
    /// explicit source.
    /// </summary>
    /// <remarks>
    /// One add-in runs in one Excel session, while roughly two dozen adapters each construct their
    /// own guard; threading this instance through every one of those call sites would be noise with
    /// no behavioural gain. A test that needs isolation passes its own instance, which the guard's
    /// constructor accepts. It starts empty, so nothing changes for a caller that never sets it.
    /// </remarks>
    public static ProtectionOwnershipSource Shared { get; } = new();

    /// <inheritdoc />
    public bool AddInOwnsProtection => _defaultChartOwned;

    /// <inheritdoc />
    /// <remarks>
    /// Keyed by sheet, so a pass on one chart cannot authorise a write to another chart's protected
    /// sheet. A single flag said "the add-in protects the one visible Gantt sheet", which
    /// multi-chart made false.
    /// </remarks>
    public bool IsOwnedFor(string? sheetName)
    {
        if (string.IsNullOrWhiteSpace(sheetName))
        {
            return _defaultChartOwned;
        }

        lock (_gate)
        {
            return _ownedProtectionOn.Contains(sheetName);
        }
    }

    /// <summary>Gets whether the add-in owns the protection on one chart's worksheet.</summary>
    /// <param name="chart">The chart the caller is about to write.</param>
    /// <returns><see langword="true"/> when the add-in applied that chart's protection.</returns>
    public bool IsOwnedFor(GanttChartRef chart)
    {
        ArgumentNullException.ThrowIfNull(chart);

        // The id survives a rename; the name does not. The default chart shares one id across every
        // un-identified first chart, so it is answered by the flag that was always its own.
        if (chart.Id.IsDefault)
        {
            return _defaultChartOwned;
        }

        lock (_gate)
        {
            return _ownedProtectionCharts.Contains(chart.Id);
        }
    }

    /// <summary>Records whether the add-in currently owns the default chart's protection.</summary>
    /// <param name="addInOwnsProtection">The ownership fact, from the configuration just read.</param>
    /// <remarks>Legacy: writes only the flag, so a caller with a chart must use the chart overload.</remarks>
    public void Set(bool addInOwnsProtection) => Set(addInOwnsProtection, chart: null);

    /// <summary>Records whether the add-in currently owns one chart's protection.</summary>
    /// <param name="addInOwnsProtection">The ownership fact, from the configuration just read.</param>
    /// <param name="chart">The chart, or <see langword="null"/> for the default chart.</param>
    public void Set(bool addInOwnsProtection, GanttChartRef? chart)
    {
        if (chart is null || string.IsNullOrWhiteSpace(chart.SheetName))
        {
            _defaultChartOwned = addInOwnsProtection;
            return;
        }

        // Write BOTH keys while the name-based question survives: the id set is authoritative, and the
        // name set keeps a legacy caller correct until C6 deletes it.
        lock (_gate)
        {
            if (addInOwnsProtection)
            {
                _ = _ownedProtectionCharts.Add(chart.Id);
                _ = _ownedProtectionOn.Add(chart.SheetName);
            }
            else
            {
                _ = _ownedProtectionCharts.Remove(chart.Id);
                _ = _ownedProtectionOn.Remove(chart.SheetName);
            }
        }

        if (chart.Id.IsDefault)
        {
            _defaultChartOwned = addInOwnsProtection;
        }
    }

    /// <summary>Forgets every chart's ownership, so the next refresh re-establishes it.</summary>
    /// <remarks>
    /// Called when the active workbook changes and when the user opts out of protection: neither
    /// fact is chart-scoped, and a stale "owned" answer would authorise a write to a sheet this
    /// session has not protected.
    /// </remarks>
    public void InvalidateAll()
    {
        _defaultChartOwned = false;
        lock (_gate)
        {
            _ownedProtectionOn.Clear();
            _ownedProtectionCharts.Clear();
        }
    }
}
