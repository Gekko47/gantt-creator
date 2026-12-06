using GanttCreator.Core;
using Moq;
using Excel = Microsoft.Office.Interop.Excel;

namespace GanttCreator.Office.ContractTests;

/// <summary>
/// The duplicate adapter's policy: copy, rename the copy's table to the next <c>tblGanttData_N</c>,
/// write a fresh sheet-scoped <c>ChartId</c>, and roll the copy back on any later failure
/// (ADR-0078 D3, D5).
/// </summary>
/// <remarks>
/// Every COM call this adapter makes is an <c>internal virtual</c> seam, so the whole sequence runs
/// on the test host. The names and the rollback are the load-bearing observations: a duplicate that
/// leaves Excel's foreign table name in place, or that leaves a half-identified copy behind, would
/// pass a "did it copy" assertion.
/// </remarks>
public sealed class ExcelChartSheetDuplicatorTests
{
    [Fact]
    public void A_copy_is_renamed_to_the_next_free_table_name_and_given_a_new_identity()
    {
        Graph graph = new();
        TestableDuplicator duplicator = Build(graph);

        ChartDuplicateOutcome outcome = duplicator.Duplicate(graph.Source);

        Assert.True(outcome.Succeeded);
        Assert.NotNull(outcome.Chart);
        Assert.NotEqual(graph.Source.Id, outcome.Chart.Id);
        Assert.Equal("Gantt (2)", outcome.Chart.SheetName);
        Assert.Equal("tblGanttData_2", outcome.Chart.DataTableName);
        Assert.Equal(["tblGanttData_2"], graph.RenamedTables);
        Assert.Equal(1, graph.CopyCalls);
        Assert.Equal(0, graph.Rollbacks);

        (string name, string refersTo) = Assert.Single(graph.NamesAdded);
        Assert.Equal(GanttWorkbookContract.ChartIdDefinedName, name);
        string stored = refersTo.Trim('=', '"');
        Assert.True(GanttChartId.TryParse(stored, out GanttChartId? storedId));
        Assert.Equal(outcome.Chart.Id, storedId);
    }

    /// <summary>
    /// The copy's inherited protection is released before the table rename.
    /// </summary>
    /// <remarks>
    /// Live defect 2026-11-29: Excel copies the sheet's protection with the sheet, a protected
    /// copy refuses <c>Shape.Left</c> on every shape, and the duplicate's scheduled refresh ended
    /// in "The specified value is out of range". The order matters — the rename and the identity
    /// write are mutations of a sheet that must not stay protected.
    /// </remarks>
    [Fact]
    public void The_copies_inherited_protection_is_released_before_the_table_rename()
    {
        Graph graph = new();
        TestableDuplicator duplicator = Build(graph);

        ChartDuplicateOutcome outcome = duplicator.Duplicate(graph.Source);

        Assert.True(outcome.Succeeded);
        Assert.Equal(1, graph.UnprotectedCopies);
        Assert.Same(graph.CopySheet.Object, graph.UnprotectedSheet);
        Assert.Equal(["copy", "unprotect", "rename"], graph.Steps);
    }

    /// <summary>A copy whose protection cannot be released is rolled back and refused.</summary>
    [Fact]
    public void A_refused_copy_unprotect_rolls_the_copy_back()
    {
        Graph graph = new() { UnprotectException = new InvalidOperationException("password") };
        TestableDuplicator duplicator = Build(graph);

        ChartDuplicateOutcome outcome = duplicator.Duplicate(graph.Source);

        Assert.Equal(ChartDuplicateRefusal.TargetProtected, outcome.Refusal);
        Assert.Equal(1, graph.Rollbacks);
        Assert.Empty(graph.RenamedTables);
        Assert.Empty(graph.NamesAdded);
    }

    [Fact]
    public void A_refused_copy_is_reported_without_a_rollback()
    {
        Graph graph = new() { CopyException = new InvalidOperationException("host refused") };
        TestableDuplicator duplicator = Build(graph);

        ChartDuplicateOutcome outcome = duplicator.Duplicate(graph.Source);

        Assert.Equal(ChartDuplicateRefusal.CopyFailed, outcome.Refusal);
        Assert.Empty(graph.RenamedTables);
        Assert.Empty(graph.NamesAdded);
        Assert.Equal(0, graph.Rollbacks);
    }

    [Fact]
    public void A_refused_rename_rolls_the_copy_back_and_writes_no_identity()
    {
        Graph graph = new() { RenameException = new InvalidOperationException("name taken") };
        TestableDuplicator duplicator = Build(graph);

        ChartDuplicateOutcome outcome = duplicator.Duplicate(graph.Source);

        Assert.Equal(ChartDuplicateRefusal.TableRenameFailed, outcome.Refusal);
        Assert.Equal(1, graph.Rollbacks);
        Assert.Empty(graph.NamesAdded);
    }

    [Fact]
    public void A_refused_identity_write_rolls_the_copy_back()
    {
        Graph graph = new() { NameException = new InvalidOperationException("name refused") };
        TestableDuplicator duplicator = Build(graph);

        ChartDuplicateOutcome outcome = duplicator.Duplicate(graph.Source);

        Assert.Equal(ChartDuplicateRefusal.IdentityWriteFailed, outcome.Refusal);
        Assert.Equal(1, graph.Rollbacks);
        Assert.Equal(["tblGanttData_2"], graph.RenamedTables);
    }

    [Fact]
    public void A_protected_sheet_refuses_before_any_copy()
    {
        Graph graph = new();
        TestableDuplicator duplicator = Build(graph, ProtectionGuardOutcome.SheetProtected);

        ChartDuplicateOutcome outcome = duplicator.Duplicate(graph.Source);

        Assert.Equal(ChartDuplicateRefusal.TargetProtected, outcome.Refusal);
        Assert.Equal(0, graph.CopyCalls);
    }

    [Fact]
    public void No_application_is_refused()
    {
        Mock<IWorksheetProtectionGuard> guard = new();
        _ = guard.Setup(g => g.Query()).Returns(ProtectionGuardOutcome.NotProtected);
        ExcelChartSheetDuplicator duplicator = new(application: null, guard.Object);

        ChartDuplicateOutcome outcome = duplicator.Duplicate(
            new GanttChartRef(GanttChartId.New(), "Gantt", GanttTableSchema.TableName));

        Assert.Equal(ChartDuplicateRefusal.NoActiveWorkbook, outcome.Refusal);
    }

    private static TestableDuplicator Build(Graph graph, ProtectionGuardOutcome protection = ProtectionGuardOutcome.NotProtected)
    {
        Mock<IWorksheetProtectionGuard> guard = new();
        _ = guard.Setup(g => g.Query()).Returns(protection);
        return new TestableDuplicator(graph, guard.Object);
    }

    /// <summary>
    /// A workbook graph whose sheets, tables and names are plain objects the seams hand back, plus the
    /// mutations the adapter must perform.
    /// </summary>
    private sealed class Graph
    {
        public Graph()
        {
            _ = Application.SetupGet(a => a.ActiveWorkbook).Returns(Workbook.Object);
            _ = Workbook.SetupGet(w => w.Sheets).Returns(SheetCollection.Object);

            Source = new GanttChartRef(GanttChartId.New(), "Gantt", GanttTableSchema.TableName);
            SourceSheet = AddSheet("Gantt", GanttTableSchema.TableName);
            _ = AddSheet("Notes");
            CopySheet = AddSheet("Gantt (2)", "tblGanttData8");
        }

        public Mock<Excel.Application> Application { get; } = new();

        public Mock<Excel.Workbook> Workbook { get; } = new();

        public Mock<Excel.Sheets> SheetCollection { get; } = new();

        public GanttChartRef Source { get; }

        public Mock<Excel.Worksheet> SourceSheet { get; }

        public Mock<Excel.Worksheet> CopySheet { get; }

        public Excel.Worksheet? ActiveSheet { get; set; }

        public List<Mock<Excel.Worksheet>> SheetOrder { get; } = [];

        public Dictionary<Excel.Worksheet, Mock<Excel.ListObjects>> Tables { get; } = [];

        public Dictionary<Excel.Worksheet, List<Mock<Excel.ListObject>>> TableOrder { get; } = [];

        public Dictionary<Excel.Worksheet, string> SheetNames { get; } = [];

        public Dictionary<Excel.ListObject, string> TableNames { get; } = [];

        public List<string> RenamedTables { get; } = [];

        public List<(string Name, string RefersTo)> NamesAdded { get; } = [];

        public Exception? CopyException { get; init; }

        public Exception? UnprotectException { get; init; }

        public Exception? RenameException { get; init; }

        /// <summary>The mutations in the order the adapter performed them.</summary>
        public List<string> Steps { get; } = [];

        public int UnprotectedCopies { get; set; }

        public Excel.Worksheet? UnprotectedSheet { get; set; }

        public Exception? NameException { get; init; }

        public int CopyCalls { get; set; }

        public int Rollbacks { get; set; }

        public Mock<Excel.Worksheet> AddSheet(string name, string? tableName = null)
        {
            Mock<Excel.Worksheet> sheet = new();
            SheetOrder.Add(sheet);
            SheetNames[sheet.Object] = name;

            Mock<Excel.ListObjects> tables = new();
            Tables[sheet.Object] = tables;
            List<Mock<Excel.ListObject>> order = [];
            TableOrder[sheet.Object] = order;

            if (tableName is not null)
            {
                Mock<Excel.ListObject> table = new();
                order.Add(table);
                TableNames[table.Object] = tableName;
            }

            return sheet;
        }
    }

    /// <summary>
    /// The copy release supplies the one deterministic sentinel, never <c>Type.Missing</c>: a
    /// user-password source refuses immediately instead of prompting (review F8).
    /// </summary>
    [Fact]
    public void The_copy_release_passes_the_namespaced_sentinel()
    {
        var worksheet = new Mock<Excel.Worksheet>();
        var duplicator = new ExcelChartSheetDuplicator(new Mock<Excel.Application>().Object);

        duplicator.UnprotectCopy(worksheet.Object);

        worksheet.Verify(
            w => w.Unprotect(WorksheetProtectionReleaseSentinel.Value),
            Times.Once);
    }

    /// <summary>The adapter with every COM seam substituted by the graph.</summary>
    private sealed class TestableDuplicator(Graph graph, IWorksheetProtectionGuard guard)
        : ExcelChartSheetDuplicator(graph.Application.Object, guard)
    {
        internal override Excel.Workbook? GetActiveWorkbook(Excel.Application application) =>
            graph.Workbook.Object;

        internal override Excel.Sheets? GetSheets(Excel.Workbook workbook) => graph.SheetCollection.Object;

        internal override int GetSheetCount(Excel.Sheets sheets) => graph.SheetOrder.Count;

        internal override object? GetSheetAt(Excel.Sheets sheets, int index) =>
            graph.SheetOrder[index - 1].Object;

        internal override Excel.ListObjects? GetListObjects(Excel.Worksheet worksheet) =>
            graph.Tables.TryGetValue(worksheet, out Mock<Excel.ListObjects>? tables) ? tables.Object : null;

        internal override int GetTableCount(Excel.ListObjects tables) => TableList(tables).Count;

        internal override object? GetTableAt(Excel.ListObjects tables, int index) =>
            TableList(tables)[index - 1].Object;

        internal override string GetTableName(Excel.ListObject table) => graph.TableNames[table];

        internal override string GetSheetName(Excel.Worksheet worksheet) => graph.SheetNames[worksheet];

        internal override void CopySheet(Excel.Worksheet source)
        {
            graph.CopyCalls++;
            graph.Steps.Add("copy");
            if (graph.CopyException is { } exception)
            {
                throw exception;
            }

            graph.ActiveSheet = graph.CopySheet.Object;
        }

        internal override void UnprotectCopy(Excel.Worksheet copy)
        {
            graph.Steps.Add("unprotect");
            if (graph.UnprotectException is { } exception)
            {
                throw exception;
            }

            graph.UnprotectedCopies++;
            graph.UnprotectedSheet = copy;
        }

        internal override Excel.Worksheet? GetActiveSheet(Excel.Application application) => graph.ActiveSheet;

        internal override void SetTableName(Excel.ListObject table, string nameText)
        {
            graph.Steps.Add("rename");
            if (graph.RenameException is { } exception)
            {
                throw exception;
            }

            graph.TableNames[table] = nameText;
            graph.RenamedTables.Add(nameText);
        }

        internal override void AddSheetName(Excel.Worksheet worksheet, string nameText, string refersTo)
        {
            if (graph.NameException is { } exception)
            {
                throw exception;
            }

            graph.NamesAdded.Add((nameText, refersTo));
        }

        internal override void HideThenDelete(Excel.Worksheet worksheet) => graph.Rollbacks++;

        private List<Mock<Excel.ListObject>> TableList(Excel.ListObjects tables)
        {
            foreach (KeyValuePair<Excel.Worksheet, Mock<Excel.ListObjects>> pair in graph.Tables)
            {
                if (ReferenceEquals(pair.Value.Object, tables))
                {
                    return graph.TableOrder[pair.Key];
                }
            }

            throw new InvalidOperationException("The table collection is not part of the graph.");
        }
    }
}
