using System.Globalization;
using System.Runtime.InteropServices;
using GanttCreator.Core;
using Xunit.Abstractions;
using Excel = Microsoft.Office.Interop.Excel;

namespace GanttCreator.Office.IntegrationTests;

/// <summary>
/// Live-Excel gate for R5.26 (Option B′): the add-in adopts a reopened workbook's passwordless
/// worksheet protection, leaves an opted-out workbook as the user saved it, refuses to adopt a
/// password-protected sheet, and adopts a second chart on entry without touching the first.
/// </summary>
/// <remarks>
/// <para>
/// <b>Why live.</b> The whole feature is host behaviour. Excel persists
/// <c>ProtectContents</c>/<c>ProtectDrawingObjects</c> but not <c>UserInterfaceOnly</c>, so a sheet
/// protected before saving reopens fully protected; whether the host accepts the reconciler's
/// <c>Read → Unprotect → Protect</c> cycle, whether a password refuses the release, and whether the
/// first command then writes are all facts only a real Excel can answer. The contract suites
/// substitute the port, so the cycle is exercised here and nowhere else.
/// </para>
/// <para>
/// <b>No packed add-in.</b> Like the sibling <c>ProtectionArmingIntegrationTests</c> and
/// <c>ProtectionToggleIntegrationTests</c>, these bodies drive the ports and the reconciler
/// directly and never call <see cref="OfficeFixture.RegisterXll"/>. Loading the pack starts the live
/// scheduler in the same Excel instance, whose automatic refresh also protects the sheet (ADR-0055)
/// and would race these assertions.
/// </para>
/// <para>
/// <b>WorkbookOpen versus WorkbookActivate.</b> The production
/// <c>ExcelApplicationAdapter.SubscribeWorkbookActivated</c> deliberately collapses both events into
/// one callback, so the production seam cannot report which arrived first. The reopened-workbook
/// case therefore attaches the raw <see cref="Excel.AppEvents_Event"/> handlers around
/// <c>Workbooks.Open</c> and records the order the host actually delivered. The order is host
/// behaviour and is asserted on nothing; an empty record means the automated host delivered neither
/// event and is stated in the output rather than hidden.
/// </para>
/// </remarks>
public class OpenTimeProtectionReconcileIntegrationTests(ITestOutputHelper output)
{
    private readonly ITestOutputHelper _output = output;

    /// <summary>
    /// A workbook the add-in protected before saving is reopened fully protected; the reconcile
    /// releases it, re-applies the add-in's own protection, claims the chart, and the first
    /// <b>Add activity</b> writes without a manual Refresh.
    /// </summary>
    [Trait("Category", "OfficeIntegration")]
    [Fact]
    public async Task A_reopened_workbook_is_adopted_and_accepts_a_row_insert()
    {
        OfficeFixture fixture = new();
        fixture.SuppressLeakSignal = true;
        string path = TempWorkbookPath();
        try
        {
            await fixture.InitializeAsync().ConfigureAwait(true);

            using OfficeFixture.ComScope scope = new();
            Excel.Workbook workbook = scope.Track(fixture.CreateWorkbook());
            Assert.True(new ExcelWorkbookInitialiser(fixture.Excel).Initialise().Succeeded);

            // The state the add-in leaves at rest: protected with its own arguments and no password.
            var port = new ExcelWorksheetProtectionPort(
                fixture.Excel,
                trace: _output.WriteLine,
                preferences: new ProtectionPreferences());
            Assert.True(port.Protect(repairCells: true).Succeeded);

            workbook.SaveAs(path, Excel.XlFileFormat.xlOpenXMLWorkbook);
            workbook.Close(SaveChanges: false);
            fixture.MarkWorkbookClosed(workbook);

            // ---- Delivery-order observation (diagnostic only; the raw events, not the product seam) ----
            List<string> delivery = [];
            Excel.AppEvents_Event? events = fixture.Excel as Excel.AppEvents_Event;
            Excel.AppEvents_WorkbookActivateEventHandler onActivate =
                _ => delivery.Add("WorkbookActivate");
            Excel.AppEvents_WorkbookOpenEventHandler onOpen =
                _ => delivery.Add("WorkbookOpen");
            bool activateAttached = false;
            bool openAttached = false;
            if (events is not null)
            {
                try
                {
                    events.WorkbookActivate += onActivate;
                    activateAttached = true;
                }
                catch (COMException ex)
                {
                    _output.WriteLine("WorkbookActivate observation not attached: " + ex.Message);
                }

                try
                {
                    events.WorkbookOpen += onOpen;
                    openAttached = true;
                }
                catch (COMException ex)
                {
                    _output.WriteLine("WorkbookOpen observation not attached: " + ex.Message);
                }
            }

            Excel.Workbook reopened;
            try
            {
                Excel.Workbooks workbooks = scope.Track(fixture.Excel.Workbooks);
                reopened = workbooks.Open(path);
            }
            finally
            {
                if (events is not null)
                {
                    if (activateAttached)
                    {
                        try
                        {
                            events.WorkbookActivate -= onActivate;
                        }
                        catch (COMException ex)
                        {
                            _output.WriteLine("WorkbookActivate observation not detached: " + ex.Message);
                        }
                    }

                    if (openAttached)
                    {
                        try
                        {
                            events.WorkbookOpen -= onOpen;
                        }
                        catch (COMException ex)
                        {
                            _output.WriteLine("WorkbookOpen observation not detached: " + ex.Message);
                        }
                    }
                }
            }

            _output.WriteLine(
                delivery.Count == 0
                    ? "workbook activation delivery order: <none observed by this host>"
                    : "workbook activation delivery order: " + string.Join(" -> ", delivery));

            Excel.Worksheet sheet = scope.Track(
                FindSheet(reopened, GanttWorkbookContract.GanttSheetLabel));
            sheet.Activate();

            // The reopen state: protected, with no UserInterfaceOnly (Excel does not persist it).
            Assert.True(sheet.ProtectContents);
            Assert.True(sheet.ProtectDrawingObjects);

            ExcelGanttChartLocator locator = new(fixture.Excel);
            GanttChartRef? chart = locator.FindChartForSheet(sheet.Name);
            Assert.NotNull(chart);

            ProtectionArmingState arming = new();
            ProtectionOwnershipSource ownership = new();
            var reconciler = new WorksheetProtectionReconciler(
                port, arming, ownership, _output.WriteLine);

            Assert.True(reconciler.TryAdopt(chart, protects: true));
            Assert.True(arming.IsArmedFor(chart!.Id));
            Assert.True(ownership.IsOwnedFor(chart));
            Assert.True(sheet.ProtectContents);
            Assert.True(sheet.ProtectDrawingObjects);
            Assert.True(sheet.EnableOutlining);
            _output.WriteLine("reopened workbook adopted: armed, owned, re-protected with outlining");

            // Wrap the exact materialiser the inserter would build, so the inner typed refusal is
            // captured for the failure message without changing the insert's behaviour.
            //
            // Production composes ONE ownership source for the whole session: the reconciler claims
            // into ProtectionOwnershipSource.Shared, and both the insert guard and the materialiser's
            // own guard default to that same instance (ExcelGanttRowInserter.cs:36-37,352;
            // ExcelTypeOptionsMaterialiser.cs:24-25; ExcelWorksheetProtectionGuard.cs:75-76). This
            // test isolates that fact with a local instance, so the same instance must reach every
            // consumer. Passing no guard here let the materialiser default to `.Shared`, which the
            // local reconciler never claimed, and the insert was refused TargetProtected.
            var typeOptions = new RecordingTypeOptionsMaterialiser(
                new ExcelTypeOptionsMaterialiser(
                    fixture.Excel,
                    protectionGuard: new ExcelWorksheetProtectionGuard(fixture.Excel, ownership),
                    chart: chart,
                    trace: _output.WriteLine,
                    protectionPort: port,
                    armingState: arming));
            var inserter = new ExcelGanttRowInserter(
                fixture.Excel,
                new ExcelWorksheetProtectionGuard(fixture.Excel, ownership),
                typeOptions);
            GanttRowInsertOutcome insert = inserter.Insert(
                GanttEntityType.AsPlannedActivity, () => RowId('1'));
            _output.WriteLine(
                "insert outcome=" + insert.Refusal + " inner TypeOptions="
                + typeOptions.DescribeLastEnsureCurrent());
            Assert.True(
                insert.Succeeded,
                $"the adopted sheet refused the insert: {insert.Refusal}; "
                + "inner TypeOptions outcome: " + typeOptions.DescribeLastEnsureCurrent());
            _output.WriteLine("the adopted sheet accepted a real row insert without a manual Refresh");
        }
        finally
        {
            await fixture.DisposeAsync().ConfigureAwait(true);
            TryDelete(path);
        }
    }

    /// <summary>
    /// A sheet the user protected with a password is never adopted: the release is refused, nothing
    /// is claimed, and the next insert keeps the actionable <c>TargetProtected</c> refusal rather
    /// than surfacing a raw host error.
    /// </summary>
    [Trait("Category", "OfficeIntegration")]
    [Fact]
    public async Task A_password_protected_sheet_is_not_adopted_and_the_insert_refuses_target_protected()
    {
        const string password = "r5.26-live";
        OfficeFixture fixture = new();
        fixture.SuppressLeakSignal = true;
        try
        {
            await fixture.InitializeAsync().ConfigureAwait(true);

            using OfficeFixture.ComScope scope = new();
            Excel.Workbook workbook = scope.Track(fixture.CreateWorkbook());
            Assert.True(new ExcelWorkbookInitialiser(fixture.Excel).Initialise().Succeeded);

            Excel.Worksheet sheet = scope.Track(
                FindSheet(workbook, GanttWorkbookContract.GanttSheetLabel));
            sheet.Activate();

            // The user applied their own password. The add-in stores no password, so the release
            // the reconcile needs is exactly the one the host must refuse.
            sheet.Protect(password, true, true);
            Assert.True(sheet.ProtectContents);
            Assert.True(sheet.ProtectDrawingObjects);

            var port = new ExcelWorksheetProtectionPort(
                fixture.Excel,
                trace: _output.WriteLine,
                preferences: new ProtectionPreferences());
            ExcelGanttChartLocator locator = new(fixture.Excel);
            GanttChartRef? chart = locator.FindChartForSheet(sheet.Name);
            Assert.NotNull(chart);

            ProtectionArmingState arming = new();
            ProtectionOwnershipSource ownership = new();
            var reconciler = new WorksheetProtectionReconciler(
                port, arming, ownership, _output.WriteLine);

            Assert.False(reconciler.TryAdopt(chart, protects: true));
            Assert.False(arming.IsArmedFor(chart!.Id));
            Assert.False(ownership.IsOwnedFor(chart));
            Assert.True(sheet.ProtectContents);
            _output.WriteLine("password-protected sheet: the reconcile refused and claimed nothing");

            var inserter = new ExcelGanttRowInserter(
                fixture.Excel,
                new ExcelWorksheetProtectionGuard(fixture.Excel, ownership));
            GanttRowInsertOutcome insert = inserter.Insert(
                GanttEntityType.AsPlannedActivity, () => RowId('2'));
            Assert.False(insert.Succeeded);
            Assert.Equal(GanttRowInsertRefusalReason.TargetProtected, insert.Refusal);
            _output.WriteLine("the insert refused " + insert.Refusal + ", not a raw host error");
        }
        finally
        {
            await fixture.DisposeAsync().ConfigureAwait(true);
        }
    }

    /// <summary>
    /// A workbook whose persisted <c>ProtectGanttSheet</c> marker is <c>FALSE</c> is left exactly as
    /// the user saved it: the marker survives the reopen, the reconcile makes no host call and claims
    /// nothing, and the sheet's protection flags are unchanged.
    /// </summary>
    [Trait("Category", "OfficeIntegration")]
    [Fact]
    public async Task An_opted_out_workbook_is_left_as_the_user_saved_it()
    {
        OfficeFixture fixture = new();
        fixture.SuppressLeakSignal = true;
        string path = TempWorkbookPath();
        try
        {
            await fixture.InitializeAsync().ConfigureAwait(true);

            using OfficeFixture.ComScope scope = new();
            Excel.Workbook workbook = scope.Track(fixture.CreateWorkbook());
            Assert.True(new ExcelWorkbookInitialiser(fixture.Excel).Initialise().Succeeded);

            // A protected state that a wrong reconcile would visibly change.
            var port = new ExcelWorksheetProtectionPort(
                fixture.Excel,
                trace: _output.WriteLine,
                preferences: new ProtectionPreferences());
            Assert.True(port.Protect(repairCells: true).Succeeded);

            ConfigWriteOutcome written = new ExcelConfigCatalogueWriter(fixture.Excel).WriteSettings(
                new Dictionary<string, string>(StringComparer.Ordinal)
                {
                    [GanttProtectionSwitch.SettingKey] = GanttProtectionSwitch.DisabledValue,
                });
            Assert.True(written.Succeeded, $"the opt-out write refused: {written.Refusal}");

            workbook.SaveAs(path, Excel.XlFileFormat.xlOpenXMLWorkbook);
            workbook.Close(SaveChanges: false);
            fixture.MarkWorkbookClosed(workbook);

            Excel.Workbooks workbooks = scope.Track(fixture.Excel.Workbooks);
            Excel.Workbook reopened = workbooks.Open(path);
            Excel.Worksheet sheet = scope.Track(
                FindSheet(reopened, GanttWorkbookContract.GanttSheetLabel));
            sheet.Activate();

            // Parse the marker exactly as the activation path does: from the reopened workbook, not
            // from the value the test just wrote.
            ConfigReadOutcome read = new ExcelConfigCatalogueReader(fixture.Excel).Read();
            Assert.True(read.Succeeded, $"the reopened configuration refused: {read.Refusal}");
            bool protects = GanttProtectionSwitch.Protects(read.Settings);
            Assert.False(protects, "the saved FALSE marker did not survive the reopen.");
            _output.WriteLine("reopened: ProtectGanttSheet parses to FALSE");

            bool contentsBefore = sheet.ProtectContents;
            bool shapesBefore = sheet.ProtectDrawingObjects;
            Assert.True(contentsBefore);
            Assert.True(shapesBefore);

            ExcelGanttChartLocator locator = new(fixture.Excel);
            GanttChartRef? chart = locator.FindChartForSheet(sheet.Name);
            Assert.NotNull(chart);

            ProtectionArmingState arming = new();
            ProtectionOwnershipSource ownership = new();
            var reconciler = new WorksheetProtectionReconciler(
                port, arming, ownership, _output.WriteLine);

            Assert.False(reconciler.TryAdopt(chart, protects));
            Assert.False(arming.IsArmedFor(chart!.Id));
            Assert.False(ownership.IsOwnedFor(chart));
            Assert.Equal(contentsBefore, sheet.ProtectContents);
            Assert.Equal(shapesBefore, sheet.ProtectDrawingObjects);
            _output.WriteLine("opted out: no adoption, no claim, the protection flags are unchanged");
        }
        finally
        {
            await fixture.DisposeAsync().ConfigureAwait(true);
            TryDelete(path);
        }
    }

    /// <summary>
    /// In a two-chart workbook, adopting chart two on entry arms and owns chart two only; chart one
    /// keeps its protection and its session memories.
    /// </summary>
    [Trait("Category", "OfficeIntegration")]
    [Fact]
    public async Task A_second_chart_is_adopted_on_entry_without_arming_the_first()
    {
        OfficeFixture fixture = new();
        fixture.SuppressLeakSignal = true;
        try
        {
            await fixture.InitializeAsync().ConfigureAwait(true);

            using OfficeFixture.ComScope scope = new();
            Excel.Workbook workbook = scope.Track(fixture.CreateWorkbook());
            Assert.True(new ExcelWorkbookInitialiser(fixture.Excel).Initialise().Succeeded);

            ExcelGanttChartLocator locator = new(fixture.Excel);
            GanttChartRef? first = locator.FindChartForSheet(GanttWorkbookContract.GanttSheetLabel);
            Assert.NotNull(first);

            ChartDuplicateOutcome duplicate =
                new ExcelChartSheetDuplicator(fixture.Excel).Duplicate(first);
            Assert.True(duplicate.Succeeded, $"Duplicate refused: {duplicate.Refusal}");
            Assert.NotNull(duplicate.Chart);
            GanttChartRef second = duplicate.Chart!;
            Assert.NotEqual(first!.Id, second.Id);

            // Both sheets are protected, so an adoption of either is observable and a wrong adoption
            // of chart one would be seen in the flags as well as in the session memories.
            var port = new ExcelWorksheetProtectionPort(
                fixture.Excel,
                trace: _output.WriteLine,
                preferences: new ProtectionPreferences());
            Assert.True(port.Protect(repairCells: true, first).Succeeded);
            Assert.True(port.Protect(repairCells: true, second).Succeeded);

            ProtectionArmingState arming = new();
            ProtectionOwnershipSource ownership = new();
            var reconciler = new WorksheetProtectionReconciler(
                port, arming, ownership, _output.WriteLine);

            Assert.True(reconciler.TryAdopt(second, protects: true));
            Assert.True(arming.IsArmedFor(second.Id));
            Assert.True(ownership.IsOwnedFor(second));
            Assert.False(arming.IsArmedFor(first.Id));
            Assert.False(ownership.IsOwnedFor(first));

            Excel.Worksheet firstSheet = scope.Track(FindSheet(workbook, first.SheetName));
            Assert.True(firstSheet.ProtectContents);
            _output.WriteLine(
                "chart 2 adopted; chart 1's protection and session memories are untouched");
        }
        finally
        {
            await fixture.DisposeAsync().ConfigureAwait(true);
        }
    }

    /// <summary>
    /// Records the TypeOptions materialiser's own outcome, because the insert outcome reports only
    /// <c>TypeOptionsUnavailable</c> and hides the inner typed refusal (R5.26 live gate, 2026-12-06).
    /// Test-only; the materialiser itself is the production adapter, unchanged.
    /// </summary>
    private sealed class RecordingTypeOptionsMaterialiser(ITypeOptionsMaterialiser inner)
        : ITypeOptionsMaterialiser
    {
        private TypeOptionsMaterialiseOutcome? _lastEnsureCurrent;
        private string? _failure;

        public TypeOptionsMaterialiseOutcome Materialise() => inner.Materialise();

        public TypeOptionsMaterialiseOutcome MaterialiseForRepair() => inner.MaterialiseForRepair();

        public TypeOptionsMaterialiseOutcome EnsureCurrent()
        {
            try
            {
                _lastEnsureCurrent = inner.EnsureCurrent();
                return _lastEnsureCurrent;
            }
            catch (COMException ex)
            {
                _failure = ex.Message;
                throw;
            }
        }

        public string DescribeLastEnsureCurrent() =>
            _failure is not null
                ? "host exception: " + _failure
                : _lastEnsureCurrent is { } outcome
                    ? (outcome.Refusal?.ToString() ?? "ok")
                    : "not called";
    }

    /// <summary>Finds a worksheet by name, case-insensitively (Excel's own rename rule).</summary>
    /// <param name="workbook">The workbook to search.</param>
    /// <param name="name">The sheet name.</param>
    /// <returns>The worksheet.</returns>
    private static Excel.Worksheet FindSheet(Excel.Workbook workbook, string name) =>
        workbook.Sheets
            .Cast<Excel.Worksheet>()
            .First(sheet => string.Equals(sheet.Name, name, StringComparison.OrdinalIgnoreCase));

    /// <summary>Builds a deterministic row id with the last character varied per test.</summary>
    /// <param name="suffix">The varying last character.</param>
    /// <returns>The parsed row id.</returns>
    private static GanttRowId RowId(char suffix) =>
        GanttRowId.Parse("G-0123456789abcdef0123456789abcde" + suffix);

    /// <summary>Creates a unique temp workbook path for a save/reopen case.</summary>
    /// <returns>The path.</returns>
    private static string TempWorkbookPath() =>
        Path.Combine(
            Path.GetTempPath(),
            string.Create(
                CultureInfo.InvariantCulture,
                $"GanttCreator-R526-{Guid.NewGuid():N}.xlsx"));

    /// <summary>
    /// Best-effort temp-file cleanup. The file is a test artefact, so a locked or denied file is
    /// reported rather than thrown: it must not mask the real assertion result.
    /// </summary>
    /// <param name="path">The temp workbook path.</param>
    private void TryDelete(string path)
    {
        try
        {
            if (File.Exists(path))
            {
                File.Delete(path);
            }
        }
        catch (IOException ex)
        {
            _output.WriteLine($"Temp workbook not deleted (still locked): {ex.Message}");
        }
        catch (UnauthorizedAccessException ex)
        {
            _output.WriteLine($"Temp workbook not deleted (access denied): {ex.Message}");
        }
    }
}
