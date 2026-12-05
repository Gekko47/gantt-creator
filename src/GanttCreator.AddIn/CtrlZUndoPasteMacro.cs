using ExcelDna.Integration;

namespace GanttCreator.AddIn;

/// <summary>
/// The XLL macro that <c>Application.OnUndo</c> can name so Ctrl+Z reaches the identity-based
/// paste undo. The macro exists so the spike in plan §8 has a resolvable procedure to measure;
/// production registers no <c>OnUndo</c> until that spike passes, so this is reachable only when
/// Excel or the probe names it explicitly.
/// </summary>
internal static class CtrlZUndoPasteMacro
{
    /// <summary>
    /// The macro name. Excel resolves a macro by its registered procedure name, and an
    /// <see cref="ExcelCommandAttribute"/> with no explicit name registers the method's own name,
    /// so the method carries the product-prefixed name the probe and any future <c>OnUndo</c>
    /// registration use. The spike asserts the two agree.
    /// </summary>
    internal const string ProcedureName = nameof(GanttCreatorUndoPaste);

    /// <summary>
    /// Runs the paste undo. A technical record line names the route before the command runs, so a
    /// probe can prove Ctrl+Z invoked the macro rather than Excel's own undo.
    /// </summary>
    [ExcelCommand]
    public static void GanttCreatorUndoPaste()
    {
        CommandBoundary.Instance.WriteTechnicalRecord("gantt.undo.ctrlz invoked=true");
        CommandBoundary.Instance.Run(ProcedureName, UndoPasteCommand.RunForExcel);
    }
}
