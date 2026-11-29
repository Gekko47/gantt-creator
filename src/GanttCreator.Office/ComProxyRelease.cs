using System.Runtime.InteropServices;

namespace GanttCreator.Office;

/// <summary>
/// The one best-effort release for an Excel COM proxy this add-in acquired.
/// </summary>
/// <remarks>
/// <para>
/// <c>ReleaseComObject</c>, never <c>FinalReleaseComObject</c>, because these proxies can be
/// shared with another holder in the process. A non-COM value (a test mock) is ignored.
/// </para>
/// <para>
/// Best-effort by design: a release must never change a read's outcome or escape into Excel.
/// A refused release is swallowed because the caller has already produced its answer.
/// </para>
/// </remarks>
internal static class ComProxyRelease
{
    /// <summary>Releases one acquired proxy, or ignores a null or non-COM value.</summary>
    /// <param name="proxy">The proxy this add-in acquired and does not return.</param>
    internal static void Release(object? proxy)
    {
        if (proxy is null || !Marshal.IsComObject(proxy))
        {
            return;
        }

        try
        {
            _ = Marshal.ReleaseComObject(proxy);
        }
        catch (Exception ex) when (ex is ArgumentException or COMException)
        {
            _ = ex;
        }
    }
}
