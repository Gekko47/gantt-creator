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
public partial class GanttRibbon : ExcelRibbon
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

}
