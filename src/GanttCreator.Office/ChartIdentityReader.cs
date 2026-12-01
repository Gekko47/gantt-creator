using GanttCreator.Core;
using Excel = Microsoft.Office.Interop.Excel;

namespace GanttCreator.Office;

/// <summary>
/// The one rule for "does this worksheet carry the sheet-scoped chart identity?"
/// (ADR-0078 D1, plan §15.2 R2).
/// </summary>
/// <remarks>
/// <para>
/// The integrity checker and the workbook recovery each grew their own loop over
/// <c>Worksheet.Names</c>. One rule with two readers rots: a change to the identity format has to be
/// made twice, and the copy that is missed is the one that silently stops recognising a chart.
/// This type owns the rule; the caller owns the proxies.
/// </para>
/// <para>
/// <b>Ownership.</b> The enumeration seams are supplied by the caller, because each caller already
/// has a tested seam pair and its own COM release discipline. This type releases every entry it
/// obtains through <c>at</c>, and never releases the collection it was handed: the caller's
/// <c>finally</c> still owns that release.
/// </para>
/// <para>
/// <b>Corruption reads as absence.</b> A name that refers to a cell, or whose text is not a
/// well-formed identity, is treated as no identity. A corrupt identity must not become a second
/// chart silently, so the caller keeps its finding — the safe direction.
/// </para>
/// </remarks>
internal static class ChartIdentityReader
{
    /// <summary>Answers whether one worksheet's own names contain a well-formed chart identity.</summary>
    /// <param name="names">The worksheet's own name collection; the caller owns and releases it.</param>
    /// <param name="count">The caller's tested name-count seam.</param>
    /// <param name="at">The caller's tested name-index seam.</param>
    /// <param name="release">The caller's COM release helper, applied to each entry read.</param>
    /// <returns><see langword="true"/> when a <c>GanttCreator.ChartId</c> name parses on the sheet.</returns>
    internal static bool HasIdentity(
        Excel.Names names,
        Func<Excel.Names, int> count,
        Func<Excel.Names, int, object?> at,
        Action<object?> release) =>
        ReadId(names, count, at, release) is not null;

    /// <summary>Reads one worksheet's chart identity, or <see langword="null"/> when it has none.</summary>
    /// <param name="names">The worksheet's own name collection; the caller owns and releases it.</param>
    /// <param name="count">The caller's tested name-count seam.</param>
    /// <param name="at">The caller's tested name-index seam.</param>
    /// <param name="release">The caller's COM release helper, applied to each entry read.</param>
    /// <returns>The parsed identity, or <see langword="null"/> when absent or corrupt.</returns>
    internal static GanttChartId? ReadId(
        Excel.Names names,
        Func<Excel.Names, int> count,
        Func<Excel.Names, int, object?> at,
        Action<object?> release)
    {
        ArgumentNullException.ThrowIfNull(names);
        ArgumentNullException.ThrowIfNull(count);
        ArgumentNullException.ThrowIfNull(at);
        ArgumentNullException.ThrowIfNull(release);

        try
        {
            int nameCount = count(names);
            for (int index = 1; index <= nameCount; index++)
            {
                object? entry = at(names, index);
                try
                {
                    if (entry is not Excel.Name name || !GanttWorkbookContract.IsChartIdName(name.Name))
                    {
                        continue;
                    }

                    if (!ExcelGanttChartLocator.TryReadStoredText(name.RefersTo, out string stored))
                    {
                        continue;
                    }

                    if (GanttChartId.TryParse(stored, out GanttChartId? parsed) && parsed is not null)
                    {
                        return parsed;
                    }
                }
                finally
                {
                    release(entry);
                }
            }
        }
#pragma warning disable CA1031
        catch (Exception)
        {
            // A name collection that cannot be read proves nothing. Reporting "no identity" keeps
            // the caller's finding rather than claiming a chart the add-in cannot resolve.
            return null;
        }
#pragma warning restore CA1031
        finally
        {
            // The collection is the caller's proxy, released by the caller.
        }

        return null;
    }
}
