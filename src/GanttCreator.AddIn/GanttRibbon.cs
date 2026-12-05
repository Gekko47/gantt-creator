using System.Globalization;
using System.Runtime.InteropServices;
using ExcelDna.Integration.CustomUI;
using GanttCreator.Core;
using GanttCreator.Office;

namespace GanttCreator.AddIn;

/// <summary>
/// Excel-DNA RibbonX entry point. Returns a minimal, valid RibbonX document
/// that declares a single Gantt Creator tab.
/// </summary>
/// <remarks>
/// Excel-DNA auto-discovers and registers any non-abstract
/// <see cref="ExcelRibbon"/> descendant (see
/// <c>AssemblyLoader.IsRibbonType</c>), so no .dna file change is required.
/// <see cref="GetCustomUI"/> does not call the base implementation: the base
/// reads <c>DnaLibrary.CustomUIs</c>, which is empty for this add-in and null
/// when not hosted in Excel.
/// </remarks>
[ComVisible(true)]
public class GanttRibbon : ExcelRibbon
{
    /// <summary>
    /// Excel's onLoad callback. Publishes the RibbonUI handle to
    /// <see cref="RibbonStateService"/> — the invalidate mechanism's anchor —
    /// then refreshes, so the dynamic getters are queried with the first
    /// snapshot (which includes the initial invalidation). Never throws: a
    /// throwing <c>onLoad</c> breaks the Ribbon.
    /// </summary>
    /// <param name="ribbon">The RibbonUI handle supplied by Excel.</param>
    public void OnLoad(IRibbonUI ribbon) => OnLoad(ribbon, RibbonStateService.Instance);

    /// <summary>
    /// Runs <see cref="OnLoad(IRibbonUI)"/> against an injected state service.
    /// Internal so contract tests can verify the handoff without the session
    /// singleton.
    /// </summary>
    /// <param name="ribbon">The RibbonUI handle, or null when Excel supplied none.</param>
    /// <param name="stateService">The state service receiving the handle.</param>
    internal static void OnLoad(IRibbonUI? ribbon, RibbonStateService stateService)
    {
        ArgumentNullException.ThrowIfNull(stateService);
        stateService.SetRibbon(ribbon);

        // ADR-0078 D7: every snapshot read asks for the chart the active sheet names, so the
        // title, plot dates, scale and size boxes describe the chart the user is looking at.
        // Wired here rather than in Activate because ExcelDnaUtil.Application is guaranteed
        // available at onLoad (it fires after AutoOpen) and the AddIn test host, which calls
        // Activate directly, must not resolve the developer's live Excel.
        stateService.SetChartLocator(new ExcelGanttChartLocator(ExcelDna.Integration.ExcelDnaUtil.Application));

        // Activate arms the state service subscriptions (SheetChange, workbook
        // state, selection) and performs the first refresh. ExcelDnaUtil.Application
        // is guaranteed available here (ribbon onLoad fires after AutoOpen), so the
        // auto-refresh scheduler can subscribe to sheet changes and the table
        // reader can read the live workbook.
        stateService.Activate();
    }
    /// <summary>
    /// Returns the RibbonX document for the Excel workbook RibbonID, else null.
    /// The document is stored in the RibbonResources.resx resource (a
    /// ResXFileRef to <c>RibbonResources\Ribbon.xml</c>) and read through the
    /// committed <c>RibbonResources.Designer.cs</c> accessor, so the XML never
    /// appears as a C# string literal.
    /// </summary>
    /// <param name="RibbonID">The Ribbon identifier supplied by Excel.</param>
    /// <returns>
    /// The RibbonX document, or null when the RibbonID is not the workbook.
    /// </returns>
    public override string GetCustomUI(string RibbonID)
        => !string.IsNullOrWhiteSpace(RibbonID)
           && RibbonID.Trim().Equals("Microsoft.Excel.Workbook", StringComparison.OrdinalIgnoreCase)
               ? RibbonResources.Ribbon
               : null!;

    /// <summary>
    /// Called when the user clicks the Diagnostics button. The callback is a
    /// thin error boundary: it resolves the command name and delegates to the
    /// project-wide <see cref="CommandBoundary"/>, which invokes the
    /// <see cref="DiagnosticsService"/> command and produces one log record
    /// and one user-safe dialog on failure (docs/02-ARCHITECTURE.md
    /// "Ribbon and commands": no callback contains command logic). After the
    /// boundary run the ribbon state is refreshed and invalidated (work item
    /// R1.5 decision D3: every command run through the ribbon's boundary).
    /// </summary>
    /// <param name="control">The ribbon control that raised the event.</param>
    public void OnDiagnosticsClick(IRibbonControl control)
        => OnDiagnosticsClick(control, CommandBoundary.Instance, RunDiagnostics, NotifyRibbonStateChanged);

    /// <summary>
    /// Runs the Diagnostics command across an injected boundary. Internal so
    /// contract tests can verify the routing with a deterministic boundary
    /// and a stub command instead of the singleton and the real dialog.
    /// <paramref name="onCompleted"/> runs after the boundary returns (the
    /// boundary never throws), and is the test seam for the post-command
    /// ribbon-state refresh.
    /// </summary>
    /// <param name="control">The ribbon control that raised the event, or null when unavailable.</param>
    /// <param name="boundary">The command boundary to run the command across.</param>
    /// <param name="command">The diagnostics command delegate.</param>
    /// <param name="onCompleted">Invoked once after the boundary run, or null to skip it.</param>
    internal static void OnDiagnosticsClick(
        IRibbonControl? control,
        CommandBoundary boundary,
        Action command,
        Action? onCompleted = null)
    {
        ArgumentNullException.ThrowIfNull(boundary);
        ArgumentNullException.ThrowIfNull(command);
        boundary.Run(() => ResolveCommandName(control), command, nameof(OnDiagnosticsClick));
        onCompleted?.Invoke();
    }

    /// <summary>
    /// The Diagnostics command: shows the diagnostics dialog via the
    /// project-wide singleton.
    /// </summary>
    private static void RunDiagnostics() => DiagnosticsService.Instance.ShowDiagnostics();

    /// <summary>
    /// Called when the user clicks the Open log file button. The callback is a
    /// thin error boundary exactly like the Diagnostics callback: the open
    /// command runs across the project-wide <see cref="CommandBoundary"/> and
    /// the ribbon state is refreshed afterwards (work item R1.5 decision D3).
    /// </summary>
    /// <param name="control">The ribbon control that raised the event.</param>
    public void OnOpenLogClick(IRibbonControl control)
        => OnOpenLogClick(control, CommandBoundary.Instance, RunOpenLog, NotifyRibbonStateChanged);

    /// <summary>
    /// Runs the Open-log command across an injected boundary. Internal so
    /// contract tests can verify the routing without the singletons and the
    /// real file open.
    /// </summary>
    /// <param name="control">The ribbon control that raised the event, or null when unavailable.</param>
    /// <param name="boundary">The command boundary to run the command across.</param>
    /// <param name="command">The open-log command delegate.</param>
    /// <param name="onCompleted">Invoked once after the boundary run, or null to skip it.</param>
    internal static void OnOpenLogClick(
        IRibbonControl? control,
        CommandBoundary boundary,
        Action command,
        Action? onCompleted = null)
    {
        ArgumentNullException.ThrowIfNull(boundary);
        ArgumentNullException.ThrowIfNull(command);
        boundary.Run(() => ResolveCommandName(control, nameof(OnOpenLogClick)), command, nameof(OnOpenLogClick));
        onCompleted?.Invoke();
    }

    /// <summary>
    /// The Open-log command: opens the active log file with the system default
    /// handler. A blank log path is a no-op; the control is disabled when the
    /// log is unavailable and the open itself is non-fatal.
    /// </summary>
    private static void RunOpenLog()
    {
        string? path = DiagnosticsService.Instance.LogFilePath;
        if (!string.IsNullOrWhiteSpace(path))
        {
            DiagnosticsService.OpenLogFile(path);
        }
    }

    /// <summary>
    /// Called when the user clicks the Initialise sheet button. The callback is
    /// a thin error boundary exactly like the Diagnostics callback: the
    /// initialise command runs across the project-wide
    /// <see cref="CommandBoundary"/> and the ribbon state is refreshed
    /// afterwards (work item R1.5 decision D3). The initialise command itself
    /// surfaces typed refusals; unexpected failures are translated here.
    /// </summary>
    /// <param name="control">The ribbon control that raised the event.</param>
    public void OnInitialiseSheetClick(IRibbonControl control)
        => OnInitialiseSheetClick(control, CommandBoundary.Instance, RunInitialiseSheet, NotifyRibbonStateChanged);

    /// <summary>
    /// Runs the Initialise-sheet command across an injected boundary. Internal
    /// so contract tests can verify the routing without the singletons and the
    /// real workbook mutation.
    /// </summary>
    /// <param name="control">The ribbon control that raised the event, or null when unavailable.</param>
    /// <param name="boundary">The command boundary to run the command across.</param>
    /// <param name="command">The initialise command delegate.</param>
    /// <param name="onCompleted">Invoked once after the boundary run, or null to skip it.</param>
    internal static void OnInitialiseSheetClick(
        IRibbonControl? control,
        CommandBoundary boundary,
        Action command,
        Action? onCompleted = null)
    {
        ArgumentNullException.ThrowIfNull(boundary);
        ArgumentNullException.ThrowIfNull(command);
        boundary.Run(() => ResolveCommandName(control, nameof(OnInitialiseSheetClick)), command, nameof(OnInitialiseSheetClick));
        onCompleted?.Invoke();
    }

    /// <summary>
    /// The Initialise-sheet command: runs the workbook initialiser for the
    /// current Excel session via the application command.
    /// </summary>
    private static void RunInitialiseSheet() => InitialiseSheetCommand.RunForExcel();

    /// <summary>
    /// Called when the user clicks the Validate button. The callback is a
    /// thin error boundary exactly like the Initialise-sheet callback: the
    /// validate command runs across the project-wide
    /// <see cref="CommandBoundary"/> and the ribbon state is refreshed
    /// afterwards (work item R1.5 decision D3). The validate command itself
    /// surfaces typed refusals; unexpected failures are translated here.
    /// </summary>
    /// <param name="control">The ribbon control that raised the event.</param>
    public void OnValidateSheetClick(IRibbonControl control)
        => OnValidateSheetClick(control, CommandBoundary.Instance, RunValidateSheet, NotifyRibbonStateChanged);

    /// <summary>
    /// Runs the Validate-sheet command across an injected boundary. Internal so
    /// contract tests can verify the routing without the singletons and the real
    /// workbook mutation.
    /// </summary>
    /// <param name="control">The ribbon control that raised the event, or null when unavailable.</param>
    /// <param name="boundary">The command boundary to run the command across.</param>
    /// <param name="command">The validate command delegate.</param>
    /// <param name="onCompleted">Invoked once after the boundary run, or null to skip it.</param>
    internal static void OnValidateSheetClick(
        IRibbonControl? control,
        CommandBoundary boundary,
        Action command,
        Action? onCompleted = null)
    {
        ArgumentNullException.ThrowIfNull(boundary);
        ArgumentNullException.ThrowIfNull(command);
        boundary.Run(() => ResolveCommandName(control, nameof(OnValidateSheetClick)), command, nameof(OnValidateSheetClick));
        onCompleted?.Invoke();
    }

    /// <summary>
    /// The Validate-sheet command: runs the reader → validator → reporter
    /// pipeline for the current Excel session via the application command.
    /// </summary>
    private static void RunValidateSheet() => ValidateSheetCommand.RunForExcel();

    /// <summary>
    /// Called when the user clicks the Refresh chart button. The callback is a thin
    /// error boundary exactly like the Validate one: the refresh command runs across
    /// the project-wide <see cref="CommandBoundary"/>. The ribbon state is not refreshed
    /// here: the command's own postlude republishes the snapshot for every terminal
    /// outcome, so doing it again would be a second capture of the same sheet.
    /// </summary>
    /// <param name="control">The ribbon control that raised the event.</param>
    public void OnRefreshSheetClick(IRibbonControl control)
        => OnRefreshSheetClick(control, CommandBoundary.Instance, RunRefreshSheet);

    /// <summary>
    /// Runs the Refresh-sheet command across an injected boundary. Internal so
    /// contract tests can verify the routing without the singletons and the real
    /// workbook mutation.
    /// </summary>
    /// <param name="control">The ribbon control that raised the event, or null when unavailable.</param>
    /// <param name="boundary">The command boundary to run the command across.</param>
    /// <param name="command">The refresh command delegate.</param>
    /// <param name="onCompleted">Invoked once after the boundary run, or null to skip it.</param>
    /// <remarks>
    /// Identical in shape to the Validate routing, deliberately. A refresh that took a
    /// different path — its own try/catch, its own state refresh, its own message box
    /// — would be a second command boundary, which is the one thing the architecture
    /// forbids. The command itself holds the pipeline; this holds only the error
    /// translation.
    /// </remarks>
    internal static void OnRefreshSheetClick(
        IRibbonControl? control,
        CommandBoundary boundary,
        Action command,
        Action? onCompleted = null)
    {
        ArgumentNullException.ThrowIfNull(boundary);
        ArgumentNullException.ThrowIfNull(command);
        boundary.Run(() => ResolveCommandName(control, nameof(OnRefreshSheetClick)), command, nameof(OnRefreshSheetClick));
        onCompleted?.Invoke();
    }

    /// <summary>
    /// The Refresh-sheet command: assembles the live orchestrator and runs one whole
    /// refresh for the current Excel session.
    /// </summary>
    private static void RunRefreshSheet() => RefreshSheetCommand.RunForExcel();

    /// <summary>
    /// Called when the user clicks Duplicate chart (R11.3e). The callback is a thin error
    /// boundary exactly like Refresh: the command runs across the project-wide
    /// <see cref="CommandBoundary"/>.
    /// </summary>
    /// <param name="control">The ribbon control that raised the event.</param>
    /// <remarks>
    /// No completion callback republishes the snapshot here: the command's own postlude calls
    /// <see cref="RibbonStateService.RefreshAfterTableChange"/> for every terminal outcome, so a
    /// second capture of the same sheet would be pure waste.
    /// </remarks>
    public void OnDuplicateChartClick(IRibbonControl control)
        => OnDuplicateChartClick(control, CommandBoundary.Instance, RunDuplicateChart);

    /// <summary>
    /// Runs the Duplicate-chart command across an injected boundary. Internal so contract tests
    /// can verify the routing without the singletons or a live workbook.
    /// </summary>
    /// <param name="control">The ribbon control that raised the event, or null when unavailable.</param>
    /// <param name="boundary">The command boundary to run the command across.</param>
    /// <param name="command">The duplicate command delegate.</param>
    /// <param name="onCompleted">Invoked once after the boundary run, or null to skip it.</param>
    internal static void OnDuplicateChartClick(
        IRibbonControl? control,
        CommandBoundary boundary,
        Action command,
        Action? onCompleted = null)
    {
        ArgumentNullException.ThrowIfNull(boundary);
        ArgumentNullException.ThrowIfNull(command);
        boundary.Run(() => ResolveCommandName(control, nameof(OnDuplicateChartClick)), command, nameof(OnDuplicateChartClick));
        onCompleted?.Invoke();
    }

    /// <summary>
    /// The Duplicate-chart command: copies the active chart sheet and refreshes the copy.
    /// </summary>
    private static void RunDuplicateChart() => DuplicateChartCommand.RunForExcel();

    /// <summary>
    /// Called when the user clicks Copy Editable (R6.8). The callback is a thin error
    /// boundary exactly like Refresh: the command runs across the project-wide
    /// <see cref="CommandBoundary"/> and the ribbon state is refreshed afterwards.
    /// </summary>
    /// <param name="control">The ribbon control that raised the event.</param>
    public void OnCopyEditableClick(IRibbonControl control)
        => OnCopyEditableClick(control, CommandBoundary.Instance, RunCopyEditable, NotifyRibbonStateChanged);

    /// <summary>
    /// Runs the Copy Editable command across an injected boundary. Internal so contract
    /// tests can verify the routing with a deterministic boundary and a stub command
    /// instead of the singleton and the real clipboard.
    /// </summary>
    /// <param name="control">The ribbon control that raised the event, or null when unavailable.</param>
    /// <param name="boundary">The command boundary to run the command across.</param>
    /// <param name="command">The copy command delegate.</param>
    /// <param name="onCompleted">Invoked once after the boundary run, or null to skip it.</param>
    internal static void OnCopyEditableClick(
        IRibbonControl? control,
        CommandBoundary boundary,
        Action command,
        Action? onCompleted = null)
    {
        ArgumentNullException.ThrowIfNull(boundary);
        ArgumentNullException.ThrowIfNull(command);
        boundary.Run(() => ResolveCommandName(control, nameof(OnCopyEditableClick)), command, nameof(OnCopyEditableClick));
        onCompleted?.Invoke();
    }

    /// <summary>
    /// The Copy Editable command: runs the production pipeline in the current Excel
    /// session (R6.8).
    /// </summary>
    private static void RunCopyEditable() => CopyEditableCommand.RunForExcel();

    /// <summary>
    /// Called when the user clicks Send to PowerPoint (R7.6). The callback is a thin error
    /// boundary exactly like Copy Editable: the command runs across the project-wide
    /// <see cref="CommandBoundary"/> and the ribbon state is refreshed afterwards.
    /// </summary>
    /// <param name="control">The ribbon control that raised the event.</param>
    public void OnSendToPowerPointClick(IRibbonControl control)
        => OnSendToPowerPointClick(
            control,
            CommandBoundary.Instance,
            RunSendToPowerPoint,
            NotifyRibbonStateChanged);

    /// <summary>
    /// Runs the Send to PowerPoint command across an injected boundary. Internal so contract
    /// tests can verify the routing with a deterministic boundary and a stub command instead
    /// of the singleton and a live PowerPoint.
    /// </summary>
    /// <param name="control">The ribbon control that raised the event, or null when unavailable.</param>
    /// <param name="boundary">The command boundary to run the command across.</param>
    /// <param name="command">The send command delegate.</param>
    /// <param name="onCompleted">Invoked once after the boundary run, or null to skip it.</param>
    internal static void OnSendToPowerPointClick(
        IRibbonControl? control,
        CommandBoundary boundary,
        Action command,
        Action? onCompleted = null)
    {
        ArgumentNullException.ThrowIfNull(boundary);
        ArgumentNullException.ThrowIfNull(command);
        boundary.Run(
            () => ResolveCommandName(control, nameof(OnSendToPowerPointClick)),
            command,
            nameof(OnSendToPowerPointClick));
        onCompleted?.Invoke();
    }

    /// <summary>Runs the Send to PowerPoint command in the current Excel session (R7.6).</summary>
    private static void RunSendToPowerPoint() => SendToPowerPointCommand.RunForExcel();

    /// <summary>
    /// Called when the user clicks Export PNG (R8.8). The callback is a thin error boundary
    /// exactly like Copy Editable: the command runs across the project-wide
    /// <see cref="CommandBoundary"/> and the ribbon state is refreshed afterwards.
    /// </summary>
    /// <param name="control">The ribbon control that raised the event.</param>
    public void OnExportPngClick(IRibbonControl control)
        => OnExportPngClick(
            control,
            CommandBoundary.Instance,
            RunExportPng,
            NotifyRibbonStateChanged);

    /// <summary>
    /// Runs the Export PNG command across an injected boundary. Internal so contract tests can
    /// verify the routing with a deterministic boundary and a stub command instead of the
    /// singleton and a live save dialog.
    /// </summary>
    /// <param name="control">The ribbon control that raised the event, or null when unavailable.</param>
    /// <param name="boundary">The command boundary to run the command across.</param>
    /// <param name="command">The export command delegate.</param>
    /// <param name="onCompleted">Invoked once after the boundary run, or null to skip it.</param>
    internal static void OnExportPngClick(
        IRibbonControl? control,
        CommandBoundary boundary,
        Action command,
        Action? onCompleted = null)
    {
        ArgumentNullException.ThrowIfNull(boundary);
        ArgumentNullException.ThrowIfNull(command);
        boundary.Run(
            () => ResolveCommandName(control, nameof(OnExportPngClick)),
            command,
            nameof(OnExportPngClick));
        onCompleted?.Invoke();
    }

    /// <summary>Runs the PNG export in the current Excel session (R8.8).</summary>
    private static void RunExportPng() => ExportPngCommand.RunForExcel();

    /// <summary>
    /// Called when either PNG-export target toggle is pressed (R8.8). The pressed state is
    /// advisory: the control's id names the target and the state service keeps the pair
    /// radio-style, so clicking the active row can never leave both rows unpressed.
    /// </summary>
    /// <param name="control">The menu toggle that raised the event.</param>
    /// <param name="pressed">
    /// Whether the toggle is now pressed. Unused, because the id is the key; declared because a
    /// <c>toggleButton</c> handler must match Excel's callback signature.
    /// </param>
    public void OnExportPngTargetClick(IRibbonControl control, bool pressed)
    {
        _ = pressed;
        CommandBoundary.Instance.Run(
            () => ResolveCommandName(control, nameof(OnExportPngTargetClick)),
            () => RibbonStateService.Instance.SetPngExportTarget(control?.Id),
            nameof(OnExportPngTargetClick));
    }

    /// <summary>Gets whether the clipboard target toggle is pressed (R8.8). Never throws.</summary>
    /// <param name="control">The ribbon control Excel is asking about.</param>
    /// <returns><see langword="true"/> when the clipboard is the main action's target.</returns>
    public bool GetExportPngClipboardPressed(IRibbonControl control) =>
        RibbonStateService.GetExportPngClipboardPressed(control);

    /// <summary>Gets whether the file target toggle is pressed (R8.8). Never throws.</summary>
    /// <param name="control">The ribbon control Excel is asking about.</param>
    /// <returns><see langword="true"/> when the verified file write is the main action's target.</returns>
    public bool GetExportPngFilePressed(IRibbonControl control) =>
        RibbonStateService.GetExportPngFilePressed(control);

    /// <summary>Gets the Export PNG main button's target-specific label (R8.8). Never throws.</summary>
    /// <param name="control">The ribbon control Excel is asking about.</param>
    /// <returns>The label naming the main action's current target.</returns>
    public string GetExportPngLabel(IRibbonControl control) =>
        RibbonStateService.GetExportPngLabel(control);

    /// <summary>
    /// The CHART lock toggle (owner ruling 2026-11-09): presses to flip whether the chart's elements
    /// can be dragged. One control replaces the old Unlock shape / Lock shapes pair, and its pressed
    /// state is the lock state, so it can always be found and always shows what is true.
    /// </summary>
    /// <param name="control">The ribbon control that raised the event.</param>
    /// <param name="pressed">
    /// The lock state the toggle has moved to. RibbonX supplies it for a <c>toggleButton</c>; the
    /// handler must declare it or Excel reports "Callback signature mismatch" and refuses to run it.
    /// </param>
    public void OnToggleChartLockClick(IRibbonControl control, bool pressed) =>
        CommandBoundary.Instance.Run(
            () => ResolveCommandName(control, nameof(OnToggleChartLockClick)),
            // A toggleButton's onAction receives the state the button has moved to, so the command is
            // given the requested lock rather than flipping a flag Excel has already changed.
            () => ToggleChartLockCommand.RunForExcel(pressed),
            nameof(OnToggleChartLockClick));

    /// <summary>
    /// The CELL lock toggle (owner ruling 2026-11-09): presses to flip whether the cells OUTSIDE the
    /// visible table are editable. The visible table itself is always editable.
    /// </summary>
    /// <param name="control">The ribbon control that raised the event.</param>
    /// <param name="pressed">The lock state the toggle has moved to.</param>
    public void OnToggleCellLockClick(IRibbonControl control, bool pressed) =>
        CommandBoundary.Instance.Run(
            () => ResolveCommandName(control, nameof(OnToggleCellLockClick)),
            () => ToggleCellLockCommand.RunForExcel(pressed),
            nameof(OnToggleCellLockClick));

    /// <summary>
    /// The automatic-refresh toggle (R5.20), which sits inside the Refresh split button's menu: the
    /// switch belongs to the action it governs.
    /// </summary>
    /// <param name="control">The ribbon control that raised the event.</param>
    /// <param name="pressed">
    /// The state the toggle has moved to. RibbonX supplies it for a <c>toggleButton</c>; the handler
    /// must declare it or Excel reports "Callback signature mismatch" and refuses to run it.
    /// </param>
    /// <remarks>
    /// The state service owns the write, the pending-pass cancellation and the invalidation, exactly
    /// as it does for the column-visibility rows, so this handler stays a boundary call with the
    /// requested state — never a flip of a flag Excel has already changed.
    /// </remarks>
    public void OnToggleAutoRefreshClick(IRibbonControl control, bool pressed) =>
        CommandBoundary.Instance.Run(
            () => ResolveCommandName(control, nameof(OnToggleAutoRefreshClick)),
            () => RibbonStateService.Instance.SetAutoRefresh(pressed),
            nameof(OnToggleAutoRefreshClick));

    /// <summary>Opens the read-only warnings list for the last successful render.</summary>
    public void OnWarningsClick(IRibbonControl control) =>
        CommandBoundary.Instance.Run(
            () => ResolveCommandName(control, nameof(OnWarningsClick)),
            RibbonStateService.Instance.ShowWarningsPanel,
            nameof(OnWarningsClick));

    /// <summary>Called when the user clicks the Repair configuration button.</summary>
    /// <param name="control">The ribbon control that raised the event.</param>
    public void OnRepairConfigClick(IRibbonControl control)
        => OnRepairConfigClick(control, CommandBoundary.Instance, RunRepairConfig, NotifyRibbonStateChanged);

    /// <summary>Runs the Repair configuration command across an injected boundary.</summary>
    /// <param name="control">The ribbon control, or null when unavailable.</param>
    /// <param name="boundary">The command boundary.</param>
    /// <param name="command">The repair command.</param>
    /// <param name="onCompleted">The post-command state hook.</param>
    internal static void OnRepairConfigClick(
        IRibbonControl? control,
        CommandBoundary boundary,
        Action command,
        Action? onCompleted = null)
    {
        ArgumentNullException.ThrowIfNull(boundary);
        ArgumentNullException.ThrowIfNull(command);
        boundary.Run(
            () => ResolveCommandName(control, nameof(OnRepairConfigClick)),
            command,
            nameof(OnRepairConfigClick));
        onCompleted?.Invoke();
    }

    /// <summary>Runs the production repair command.</summary>
    private static void RunRepairConfig() => RepairConfigCommand.RunForExcel();

    /// <summary>
    /// Called when the user clicks the Add activity split button's primary. The type is the
    /// family's remembered menu pick, so the button always adds what its own label names
    /// (R5.18g).
    /// </summary>
    /// <param name="control">The ribbon control that raised the event.</param>
    public void OnAddActivityClick(IRibbonControl control)
        => OnAddActivityClick(
            control,
            CommandBoundary.Instance,
            () => AddRowCommand.RunForExcel(PrimaryAddType(RibbonStateService.AddEntityFamily.Activity)),
            NotifyRibbonStateChanged);

    /// <summary>
    /// Called when the user clicks the Add milestone split button's primary; the parallel of
    /// <see cref="OnAddActivityClick(IRibbonControl)"/> for the milestone family (R5.18g).
    /// </summary>
    /// <param name="control">The ribbon control that raised the event.</param>
    public void OnAddMilestoneClick(IRibbonControl control)
        => OnAddMilestoneClick(
            control,
            CommandBoundary.Instance,
            () => AddRowCommand.RunForExcel(PrimaryAddType(RibbonStateService.AddEntityFamily.Milestone)),
            NotifyRibbonStateChanged);

    /// <summary>
    /// Called when the user clicks the Add elements split button's primary; the parallel of
    /// <see cref="OnAddActivityClick(IRibbonControl)"/> for the elements family (R5.18g).
    /// </summary>
    /// <param name="control">The ribbon control that raised the event.</param>
    public void OnAddDelineatorClick(IRibbonControl control)
        => OnAddDelineatorClick(
            control,
            CommandBoundary.Instance,
            () => AddRowCommand.RunForExcel(PrimaryAddType(RibbonStateService.AddEntityFamily.Element)),
            NotifyRibbonStateChanged);

    /// <summary>Runs the identity-checked undo of the last paste.</summary>
    /// <param name="control">The ribbon control that raised the event.</param>
    public void OnUndoPasteClick(IRibbonControl control)
        => OnUndoPasteClick(
            control,
            CommandBoundary.Instance,
            UndoPasteCommand.RunForExcel,
            NotifyRibbonStateChanged);

    /// <summary>Runs one undo-paste callback through the command boundary.</summary>
    /// <param name="control">The ribbon control.</param>
    /// <param name="boundary">The command error boundary.</param>
    /// <param name="command">The undo command to run.</param>
    /// <param name="onCompleted">The post-command state hook.</param>
    internal static void OnUndoPasteClick(
        IRibbonControl? control,
        CommandBoundary boundary,
        Action command,
        Action? onCompleted = null)
        => OnAddRowClick(control, boundary, command, nameof(OnUndoPasteClick), onCompleted);

    /// <summary>Runs the silent paste path.</summary>
    /// <param name="control">The ribbon control that raised the event.</param>
    public void OnPasteActivitiesClick(IRibbonControl control)
        => OnPasteActivitiesClick(
            control,
            CommandBoundary.Instance,
            () => PasteActivitiesCommand.RunForExcel(forcePreview: false),
            NotifyRibbonStateChanged);

    /// <summary>Runs the paste command with the preview forced.</summary>
    /// <param name="control">The ribbon control that raised the event.</param>
    public void OnPasteWithPreviewClick(IRibbonControl control)
        => OnPasteActivitiesClick(
            control,
            CommandBoundary.Instance,
            () => PasteActivitiesCommand.RunForExcel(forcePreview: true),
            NotifyRibbonStateChanged);

    /// <summary>Runs one paste callback through the command boundary.</summary>
    /// <param name="control">The ribbon control.</param>
    /// <param name="boundary">The command error boundary.</param>
    /// <param name="command">The paste command to run.</param>
    /// <param name="onCompleted">The post-command state hook.</param>
    internal static void OnPasteActivitiesClick(
        IRibbonControl? control,
        CommandBoundary boundary,
        Action command,
        Action? onCompleted = null)
        => OnAddRowClick(control, boundary, command, nameof(OnPasteActivitiesClick), onCompleted);

    /// <summary>
    /// The entity a family's primary button adds right now (R5.18g).
    /// </summary>
    /// <param name="family">The split-button family.</param>
    /// <returns>The remembered pick, or the family default when it is not permitted.</returns>
    /// <remarks>
    /// The label and the action read the same projection, which is what keeps a split button
    /// honest: a button reading "As-Built Activity" must not add an as-planned row because the
    /// callback was hard-coded before the menus became stateful.
    /// </remarks>
    internal static GanttEntityType PrimaryAddType(RibbonStateService.AddEntityFamily family) =>
        RibbonStateService.Instance.PrimaryTypeFor(family);

    /// <summary>
    /// Called when the user picks an entity from one of the Data-group menus
    /// (R5.16). The menu item id names the <see cref="GanttEntityType"/>, so one
    /// callback serves all three menus and no type list is authored twice.
    /// </summary>
    /// <param name="control">The ribbon control that raised the event.</param>
    /// <remarks>
    /// The pick is remembered before the command runs (R5.18g), so the family's primary
    /// button follows it and Excel is asked for that button's label again. A refused add is
    /// still a choice the user made.
    /// </remarks>
    public void OnAddEntityClick(IRibbonControl control)
    {
        if (!TryParseEntityMenuId(TryReadControlId(control), out GanttEntityType type))
        {
            RibbonStateService.WriteStatusBar(
                "That add action is not recognised. Use the ribbon list to choose an entity.");
            return;
        }

        RibbonStateService.Instance.RememberAddedType(type);

        OnAddRowClick(
            control,
            CommandBoundary.Instance,
            () => AddRowCommand.RunForExcel(type),
            nameof(OnAddEntityClick),
            NotifyRibbonStateChanged);
    }

    /// <summary>
    /// The visible label for an entity menu item, projected from the catalogue
    /// so no display name is authored in the Ribbon XML (R5.16).
    /// </summary>
    /// <param name="control">The menu item Excel is asking about.</param>
    /// <returns>The catalogue display name, or an empty string for an unknown id.</returns>
    public string GetEntityMenuLabel(IRibbonControl control) =>
        GetEntityMenuLabel(TryReadControlId(control));

    /// <summary>
    /// The visible label for an add-entity split button's primary, projected from the same
    /// catalogue the menu uses (R5.18g), so the button always names the entity it adds.
    /// </summary>
    /// <param name="control">The primary button Excel is asking about.</param>
    /// <returns>The catalogue display name, or an empty string for an unknown id.</returns>
    public string GetAddEntityPrimaryLabel(IRibbonControl control) =>
        RibbonStateService.AddEntityPrimaryLabel(TryReadControlId(control), RibbonStateService.Instance);

    /// <summary>
    /// Reports the picture for an add-entity split button's primary, following the same
    /// remembered menu choice its label follows.
    /// </summary>
    /// <param name="control">The primary button's control.</param>
    /// <returns>The picture, or null when the control is not one of the three primaries.</returns>
    /// <remarks>
    /// The label already followed the last pick (R5.18g); without this the glyph would not,
    /// and the button would read "Spacer" while drawing a delineator.
    /// </remarks>
    public object? GetAddEntityPrimaryImage(IRibbonControl control) =>
        RibbonStateService.AddEntityPrimaryImage(TryReadControlId(control), RibbonStateService.Instance);

    /// <summary>
    /// Excel's <c>getEnabled</c> callback for the Critical Interval menu item
    /// (R5.16). The truth table answers by id; this named callback exists so the
    /// XML declares the gate explicitly rather than sharing the general enabled
    /// getter implicitly. It is disabled — never hidden — when no row can own the interval.
    /// </summary>
    /// <param name="control">The menu item Excel is asking about.</param>
    /// <returns><see langword="true"/> when the table holds an eligible parent.</returns>
    public bool GetCriticalIntervalEnabled(IRibbonControl control) =>
        GetEnabled(control, RibbonStateService.Instance);

    /// <summary>
    /// Projects a menu item id to its catalogue display name. Never throws.
    /// </summary>
    /// <param name="itemId">The menu item id, or null.</param>
    /// <returns>The display name, or an empty string when the id names no catalogue type.</returns>
    internal static string GetEntityMenuLabel(string? itemId) =>
        TryParseEntityMenuId(itemId, out GanttEntityType type)
            ? EntityTypeCatalog.Format(type)
            : string.Empty;

    /// <summary>
    /// Parses an entity menu item id (<c>ent</c> + the
    /// <see cref="GanttEntityType"/> name) back to its type. The name must match
    /// the enum exactly, so a numeric or combined value cannot smuggle in a type
    /// the catalogue does not define.
    /// </summary>
    /// <param name="itemId">The menu item id, or null.</param>
    /// <param name="type">The parsed type when the method returns <see langword="true"/>.</param>
    /// <returns><see langword="true"/> when the id names a catalogue type.</returns>
    internal static bool TryParseEntityMenuId(string? itemId, out GanttEntityType type)
    {
        type = default;
        if (string.IsNullOrWhiteSpace(itemId)
            || !itemId.StartsWith(RibbonControlIds.EntityMenuItemPrefix, StringComparison.Ordinal))
        {
            return false;
        }

        string name = itemId[RibbonControlIds.EntityMenuItemPrefix.Length..];
        return Enum.TryParse(name, ignoreCase: false, out type)
            && string.Equals(Enum.GetName(type), name, StringComparison.Ordinal)
            && EntityTypeCatalog.GetDefinition(type) is not null;
    }

    /// <summary>
    /// Reads a control's id, treating a COM probe failure as an absent id. The
    /// callbacks that parse an id must never throw into Excel's dispatch.
    /// </summary>
    /// <param name="control">The ribbon control, or null.</param>
    /// <returns>The id, or null when it cannot be read.</returns>
    private static string? TryReadControlId(IRibbonControl? control)
    {
        // CA1031: this reads Excel's own COM ribbon object, not the state service, so
        // RibbonGetter does not apply; a probe failure degrades to an absent id and
        // each caller then uses its fallback command name.
#pragma warning disable CA1031
        try
        {
            return control?.Id;
        }
        catch
        {
            return null;
        }
#pragma warning restore CA1031
    }

    /// <summary>Runs the Add activity callback across an injected boundary.</summary>
    /// <param name="control">The ribbon control.</param>
    /// <param name="boundary">The command boundary.</param>
    /// <param name="command">The add-row command.</param>
    /// <param name="onCompleted">The post-command state hook.</param>
    internal static void OnAddActivityClick(IRibbonControl? control, CommandBoundary boundary, Action command, Action? onCompleted = null)
        => OnAddRowClick(control, boundary, command, nameof(OnAddActivityClick), onCompleted);

    /// <summary>Runs the Add milestone callback across an injected boundary.</summary>
    /// <param name="control">The ribbon control.</param>
    /// <param name="boundary">The command boundary.</param>
    /// <param name="command">The add-row command.</param>
    /// <param name="onCompleted">The post-command state hook.</param>
    internal static void OnAddMilestoneClick(IRibbonControl? control, CommandBoundary boundary, Action command, Action? onCompleted = null)
        => OnAddRowClick(control, boundary, command, nameof(OnAddMilestoneClick), onCompleted);

    /// <summary>Runs the Add delineator callback across an injected boundary.</summary>
    /// <param name="control">The ribbon control.</param>
    /// <param name="boundary">The command boundary.</param>
    /// <param name="command">The add-row command.</param>
    /// <param name="onCompleted">The post-command state hook.</param>
    internal static void OnAddDelineatorClick(IRibbonControl? control, CommandBoundary boundary, Action command, Action? onCompleted = null)
        => OnAddRowClick(control, boundary, command, nameof(OnAddDelineatorClick), onCompleted);

    /// <summary>
    /// Called when the user clicks Promote to parent. The callback is a thin error
    /// boundary, exactly like the add-row clicks: it resolves the command name and
    /// delegates to <see cref="CommandBoundary"/>, which produces one log record
    /// and one user-safe dialog on an unexpected failure. A typed planner or
    /// mutation refusal is presented by the command itself (R5.3 D6); the ribbon
    /// state is refreshed and invalidated after every run (R1.5 D3).
    /// </summary>
    /// <param name="control">The ribbon control that raised the event.</param>
    public void OnPromoteToParentClick(IRibbonControl control) =>
        OnPromoteToParentClick(control, CommandBoundary.Instance, PromoteToParentCommand.RunForExcel, NotifyRibbonStateChanged);
    /// <summary>
    /// Runs <see cref="OnPromoteToParentClick(IRibbonControl)"/> against an
    /// injected boundary. Internal so contract tests can verify the routing
    /// without the session singleton.
    /// </summary>
    /// <param name="control">The ribbon control, or null when unavailable.</param>
    /// <param name="boundary">The command error boundary.</param>
    /// <param name="command">The promote command to run.</param>
    /// <param name="onCompleted">The post-command state hook.</param>
    internal static void OnPromoteToParentClick(IRibbonControl? control, CommandBoundary boundary, Action command, Action? onCompleted = null)
        => OnAddRowClick(control, boundary, command, nameof(OnPromoteToParentClick), onCompleted);

    /// <summary>
    /// Called when the user clicks Demote to child. The callback is a thin error
    /// boundary, exactly like the add-row clicks: it resolves the command name and
    /// delegates to <see cref="CommandBoundary"/>, which produces one log record
    /// and one user-safe dialog on an unexpected failure. A typed planner or
    /// mutation refusal is presented by the command itself (R5.3 D6); the ribbon
    /// state is refreshed and invalidated after every run (R1.5 D3).
    /// </summary>
    /// <param name="control">The ribbon control that raised the event.</param>
    public void OnDemoteToChildClick(IRibbonControl control) =>
        OnDemoteToChildClick(control, CommandBoundary.Instance, DemoteToChildCommand.RunForExcel, NotifyRibbonStateChanged);

    /// <summary>
    /// Runs <see cref="OnDemoteToChildClick(IRibbonControl)"/> against an
    /// injected boundary. Internal so contract tests can verify the routing
    /// without the session singleton.
    /// </summary>
    /// <param name="control">The ribbon control, or null when unavailable.</param>
    /// <param name="boundary">The command error boundary.</param>
    /// <param name="command">The demote command to run.</param>
    /// <param name="onCompleted">The post-command state hook.</param>
    internal static void OnDemoteToChildClick(IRibbonControl? control, CommandBoundary boundary, Action command, Action? onCompleted = null)
        => OnAddRowClick(control, boundary, command, nameof(OnDemoteToChildClick), onCompleted);

    /// <summary>
    /// Called when the user clicks Move up. The callback is a thin error
    /// boundary, exactly like the promote and demote clicks; the move
    /// command itself owns outcome-to-message translation and stays silent
    /// at the boundary of the selection's set (R5.4 D4). The ribbon state is
    /// refreshed and invalidated after every run (R1.5 D3).
    /// </summary>
    /// <param name="control">The ribbon control that raised the event.</param>
    public void OnMoveUpClick(IRibbonControl control) =>
        OnMoveUpClick(control, CommandBoundary.Instance, MoveUpCommand.RunForExcel, NotifyRibbonStateChanged);

    /// <summary>
    /// Runs <c>OnMoveUpClick</c> against an injected boundary. Internal so
    /// contract tests can verify the routing without the session singleton.
    /// </summary>
    /// <param name="control">The ribbon control, or null when unavailable.</param>
    /// <param name="boundary">The command error boundary.</param>
    /// <param name="command">The move-up command to run.</param>
    /// <param name="onCompleted">The post-command state hook.</param>
    internal static void OnMoveUpClick(IRibbonControl? control, CommandBoundary boundary, Action command, Action? onCompleted = null)
        => OnAddRowClick(control, boundary, command, nameof(OnMoveUpClick), onCompleted);

    /// <summary>
    /// Called when the user clicks Move down: the mirror of
    /// <c>OnMoveUpClick</c>, silent at the bottom of the selection's
    /// set (R5.4 D4).
    /// </summary>
    /// <param name="control">The ribbon control that raised the event.</param>
    public void OnMoveDownClick(IRibbonControl control) =>
        OnMoveDownClick(control, CommandBoundary.Instance, MoveDownCommand.RunForExcel, NotifyRibbonStateChanged);

    /// <summary>
    /// Runs <c>OnMoveDownClick</c> against an injected boundary. Internal so
    /// contract tests can verify the routing without the session singleton.
    /// </summary>
    /// <param name="control">The ribbon control, or null when unavailable.</param>
    /// <param name="boundary">The command error boundary.</param>
    /// <param name="command">The move-down command to run.</param>
    /// <param name="onCompleted">The post-command state hook.</param>
    internal static void OnMoveDownClick(IRibbonControl? control, CommandBoundary boundary, Action command, Action? onCompleted = null)
        => OnAddRowClick(control, boundary, command, nameof(OnMoveDownClick), onCompleted);

    /// <summary>
    /// Called when the user clicks Remove: the destructive remove
    /// command (R5.4 D6) confirms before the mutator runs, so the
    /// callback is the same thin error boundary as the other
    /// mutating clicks. A declined confirmation never reaches the
    /// boundary.
    /// </summary>
    /// <param name="control">The ribbon control that raised the event.</param>
    public void OnRemoveClick(IRibbonControl control) =>
        OnRemoveClick(control, CommandBoundary.Instance, RemoveCommand.RunForExcel, NotifyRibbonStateChanged);

    /// <summary>
    /// Runs <see cref="OnRemoveClick(IRibbonControl)"/> against an
    /// injected boundary. Internal so contract tests can verify the
    /// routing without the session singleton.
    /// </summary>
    /// <param name="control">The ribbon control, or null when unavailable.</param>
    /// <param name="boundary">The command error boundary.</param>
    /// <param name="command">The remove command to run.</param>
    /// <param name="onCompleted">The post-command state hook.</param>
    internal static void OnRemoveClick(IRibbonControl? control, CommandBoundary boundary, Action command, Action? onCompleted = null)
        => OnAddRowClick(control, boundary, command, nameof(OnRemoveClick), onCompleted);

    /// <summary>
    /// Called when the user clicks Expand all groups: every parent/child group
    /// in the table is expanded at once (R5.4). The command is silent on
    /// success and on a sheet with no group; only a refusal is presented.
    /// </summary>
    /// <param name="control">The ribbon control that raised the event.</param>
    public void OnExpandAllGroupsClick(IRibbonControl control) =>
        OnExpandAllGroupsClick(
            control,
            CommandBoundary.Instance,
            () => CollapseGroupsCommand.RunForExcel(OutlineCollapseDirection.Expand),
            NotifyRibbonStateChanged);

    /// <summary>
    /// Runs <see cref="OnExpandAllGroupsClick(IRibbonControl)"/> against an
    /// injected boundary. Internal so contract tests can verify the routing
    /// without the session singleton.
    /// </summary>
    /// <param name="control">The ribbon control, or null when unavailable.</param>
    /// <param name="boundary">The command error boundary.</param>
    /// <param name="command">The expand-all command to run.</param>
    /// <param name="onCompleted">The post-command state hook.</param>
    internal static void OnExpandAllGroupsClick(IRibbonControl? control, CommandBoundary boundary, Action command, Action? onCompleted = null)
        => OnAddRowClick(control, boundary, command, nameof(OnExpandAllGroupsClick), onCompleted);

    /// <summary>
    /// Called when the user clicks Collapse all groups: every parent/child
    /// group in the table is collapsed at once (R5.4). The mirror of
    /// <see cref="OnExpandAllGroupsClick(IRibbonControl)"/>.
    /// </summary>
    /// <param name="control">The ribbon control that raised the event.</param>
    public void OnCollapseAllGroupsClick(IRibbonControl control) =>
        OnCollapseAllGroupsClick(
            control,
            CommandBoundary.Instance,
            () => CollapseGroupsCommand.RunForExcel(OutlineCollapseDirection.Collapse),
            NotifyRibbonStateChanged);

    /// <summary>
    /// Runs <see cref="OnCollapseAllGroupsClick(IRibbonControl)"/> against an
    /// injected boundary. Internal so contract tests can verify the routing
    /// without the session singleton.
    /// </summary>
    /// <param name="control">The ribbon control, or null when unavailable.</param>
    /// <param name="boundary">The command error boundary.</param>
    /// <param name="command">The collapse-all command to run.</param>
    /// <param name="onCompleted">The post-command state hook.</param>
    internal static void OnCollapseAllGroupsClick(IRibbonControl? control, CommandBoundary boundary, Action command, Action? onCompleted = null)
        => OnAddRowClick(control, boundary, command, nameof(OnCollapseAllGroupsClick), onCompleted);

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
        if (GanttPlotMargins.TryParse(id, out GanttPlotMargin margin))
        {
            stateService.SetMargin(margin);
        }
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
    /// Returns the current custom margin in centimetres. The ribbon edit
    /// box asks for this through getText; the answer comes from the
    /// state service snapshot. Never throws.
    /// </summary>
    /// <param name="control">The ribbon control Excel is asking about.</param>
    public string GetMarginCm(IRibbonControl control) => GetMarginCm(control, RibbonStateService.Instance);

    /// <summary>
    /// Runs <see cref="GetMarginCm(IRibbonControl)"/> against an
    /// injected state service. Internal so contract tests can verify the
    /// routing without the session singleton. Never throws.
    /// </summary>
    /// <param name="control">The ribbon control, or null when unavailable.</param>
    /// <param name="stateService">The state service answering from its snapshot.</param>
    /// <returns>The custom margin in centimetres, formatted with the invariant culture.</returns>
    internal static string GetMarginCm(IRibbonControl? control, RibbonStateService stateService)
    {
        _ = control;
        ArgumentNullException.ThrowIfNull(stateService);
        return RibbonGetter.Read(stateService, s => s.GetMarginCm().ToString(CultureInfo.InvariantCulture), GanttPlotMargins.DefaultCustomCm.ToString(CultureInfo.InvariantCulture));
    }

    /// <summary>
    /// Returns whether the custom-margin edit box is enabled. It is
    /// enabled only on a ready chart with the margin set to Custom, so
    /// the box cannot be edited while a fixed preset is selected or no
    /// chart is present. Never throws.
    /// </summary>
    /// <param name="control">The ribbon control Excel is asking about.</param>
    public bool GetMarginCmEnabled(IRibbonControl control) => GetMarginCmEnabled(control, RibbonStateService.Instance);

    /// <summary>
    /// Runs <see cref="GetMarginCmEnabled(IRibbonControl)"/> against an
    /// injected state service. Internal so contract tests can verify the
    /// routing without the session singleton. Never throws.
    /// </summary>
    /// <param name="control">The ribbon control, or null when unavailable.</param>
    /// <param name="stateService">The state service answering from its snapshot.</param>
    /// <returns>True on a ready chart with the margin set to Custom.</returns>
    internal static bool GetMarginCmEnabled(IRibbonControl? control, RibbonStateService stateService)
    {
        _ = control;
        ArgumentNullException.ThrowIfNull(stateService);
        return RibbonGetter.Read(
            stateService,
            s => s.GetEnabled(RibbonControlIds.Margin)
                && !s.IsCustomSize()
                && s.GetMargin() == GanttPlotMargin.Custom,
            false);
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
            s => s.GetEnabled(RibbonControlIds.Margin) && !s.IsCustomSize(),
            false);
    }

    /// <summary>
    /// Called when the user commits an edit to the custom-margin edit
    /// box. The new text is parsed with the invariant culture and
    /// persisted, then the ribbon state is refreshed; an unparsable
    /// value is a no-op so a partial keystroke cannot corrupt the
    /// stored margin. Never throws.
    /// </summary>
    /// <param name="control">The ribbon control that raised the event.</param>
    /// <param name="text">The edited text Excel passes on commit.</param>
    public void OnMarginCmChange(IRibbonControl control, string text)
        => OnMarginCmChange(control, text, RibbonStateService.Instance);

    /// <summary>
    /// Runs <see cref="OnMarginCmChange(IRibbonControl, string)"/>
    /// against an injected state service. Internal so contract tests can
    /// verify the routing without the session singleton. Never throws.
    /// </summary>
    /// <param name="control">The ribbon control, or null when unavailable.</param>
    /// <param name="text">The edited text Excel passes on commit, or null in tests.</param>
    /// <param name="stateService">The state service receiving the setting.</param>
    internal static void OnMarginCmChange(IRibbonControl? control, string? text, RibbonStateService stateService)
    {
        _ = control;
        ArgumentNullException.ThrowIfNull(stateService);
        if (double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out double cm))
        {
            stateService.SetMarginCm(cm);
        }
    }

    /// <summary>
    /// The plot height readout (R5.16a). Never throws.
    /// </summary>
    /// <remarks>
    /// The width has no readout of its own since 2026-11-27 (owner ruling): the
    /// <c>edtSizeWidthCm</c> box stands in its place in the same row, showing the preset's
    /// live width while it is disabled and the stored width while it is editable.
    /// </remarks>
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

    /// <summary>The custom-size width getter (R8.9). Never throws.</summary>
    /// <param name="control">The ribbon control Excel is asking about.</param>
    /// <returns>The stored width in centimetres, formatted invariantly.</returns>
    public string GetSizeWidthCm(IRibbonControl control) => GetSizeWidthCm(control, RibbonStateService.Instance);

    /// <summary>Runs <see cref="GetSizeWidthCm(IRibbonControl)"/> against an injected state service.</summary>
    internal static string GetSizeWidthCm(IRibbonControl? control, RibbonStateService stateService)
    {
        _ = control;
        ArgumentNullException.ThrowIfNull(stateService);
        // Two decimals, matching the sizeString and the readout this box replaced: with a
        // preset the figure is a derived width (29.7), and 29.70 reads as a measurement.
        return RibbonGetter.Read(
            stateService,
            s => s.GetSizeWidthCm().ToString("0.00", CultureInfo.InvariantCulture),
            CustomSizeCm.DefaultWidthCm.ToString("0.00", CultureInfo.InvariantCulture));
    }

    /// <summary>The custom-width enable gate (a ready chart in Custom size only). Never throws.</summary>
    public bool GetSizeWidthCmEnabled(IRibbonControl control) =>
        GetSizeWidthCmEnabled(control, RibbonStateService.Instance);

    /// <summary>Runs <see cref="GetSizeWidthCmEnabled(IRibbonControl)"/> against an injected state service.</summary>
    internal static bool GetSizeWidthCmEnabled(IRibbonControl? control, RibbonStateService stateService)
    {
        _ = control;
        ArgumentNullException.ThrowIfNull(stateService);
        return RibbonGetter.Read(
            stateService,
            s => s.GetEnabled(RibbonControlIds.SizeDropdown) && s.IsCustomSize(),
            false);
    }

    /// <summary>Handles a committed custom width. Never throws.</summary>
    /// <param name="control">The ribbon control that raised the event.</param>
    /// <param name="text">The edited text Excel passes on commit.</param>
    public void OnSizeWidthCmChange(IRibbonControl control, string text) =>
        OnSizeWidthCmChange(control, text, RibbonStateService.Instance);

    /// <summary>Runs <see cref="OnSizeWidthCmChange(IRibbonControl, string)"/> against an injected state service.</summary>
    internal static void OnSizeWidthCmChange(IRibbonControl? control, string? text, RibbonStateService stateService)
    {
        _ = control;
        ArgumentNullException.ThrowIfNull(stateService);
        if (double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out double cm))
        {
            stateService.SetSizeWidthCm(cm);
        }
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
        if (string.Equals(selectedId, RibbonControlIds.SizeCustomItem, StringComparison.Ordinal))
        {
            stateService.SetCustomSizeMode();
            return;
        }

        SizePreset? preset = SizePresets.ByKey(selectedId);
        if (preset is not null)
        {
            stateService.SetPreset(preset);
        }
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

