namespace GanttCreator.AddIn;

/// <summary>
/// The running Excel build, captured once at AutoOpen for the structured
/// command-error record (R9.2).
/// </summary>
/// <remarks>
/// <para>
/// The version (<c>ExcelDnaUtil.ExcelVersion</c>) identifies the release line;
/// the build identifies the exact host build, which is what a support record
/// needs to tell two patch levels apart. The read is a single guarded probe:
/// the host may be in an early-load or teardown state, so any failure leaves
/// <see cref="Build"/> null and the record writes <c>excel-build=unknown</c>.
/// </para>
/// <para>
/// The value is session-scoped, like the command boundary and the log: it is
/// captured at open and cleared at close, so a reload cannot report the
/// previous process's build.
/// </para>
/// </remarks>
internal static class OfficeBuildInfo
{
    /// <summary>Gets the probed Excel build, or null when the probe failed or has not run.</summary>
    internal static int? Build { get; private set; }

    /// <summary>
    /// Reads <c>Application.Build</c> once. Never throws; a null or foreign
    /// application, or any host failure, leaves <see cref="Build"/> null.
    /// </summary>
    /// <param name="application">The Excel application object, or null.</param>
    internal static void Probe(object? application)
    {
        Build = null;
        if (application is not Microsoft.Office.Interop.Excel.Application excel)
        {
            return;
        }

        // CA1031: the probe runs during AutoOpen against a host that may be in
        // an early-load or teardown state. A build read is diagnostic-only, so
        // any failure degrades to "unknown" and must never propagate into the
        // Excel entry point.
#pragma warning disable CA1031
        try
        {
            Build = excel.Build;
        }
        catch
        {
            Build = null;
        }
#pragma warning restore CA1031
    }

    /// <summary>Clears the captured build at session teardown.</summary>
    internal static void Reset() => Build = null;
}
