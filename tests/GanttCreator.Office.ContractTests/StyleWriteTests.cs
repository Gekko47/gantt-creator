using GanttCreator.Core;
using GanttCreator.Core.Scene;
using Microsoft.Office.Core;
using Excel = Microsoft.Office.Interop.Excel;
using Moq;

namespace GanttCreator.Office.ContractTests;

/// <summary>
/// R4.6's writer half: the resolved style actually reaches the host's fill and
/// line members, on the create path and the update path, for every shape family.
/// </summary>
/// <remarks>
/// <para>
/// Unlike the rest of <see cref="ExcelShapeWriterTests"/>, these tests do
/// <em>not</em> override the <c>ApplyStyle</c> seam. The seam exists so a test can
/// observe that the call happened; these tests instead let the real implementation
/// run against a shape that models <c>Fill</c> and <c>Line</c>, because the
/// question here is what the host was <em>written</em>, not whether a method was
/// invoked. A test that only recorded the call would pass unchanged if the body
/// wrote nothing.
/// </para>
/// <para>
/// The fake models the format objects as state, not as fixed returns, so an
/// assertion that the writer set a colour reads the value back off the host the
/// way a live shape would report it.
/// </para>
/// </remarks>
public class StyleWriteTests
{
    /// <summary>
    /// One modelled host shape: its fill and line formats, and the writes the
    /// adapter made to them, recorded in order so the
    /// <c>Solid()</c>/<c>Patterned()</c> sequence is assertable.
    /// </summary>
    /// <param name="fillOverride">A fill format to substitute, for the style paths.</param>
    /// <param name="lineOverride">A line format to substitute, for the style paths.</param>
    /// <param name="primitiveId">
    /// The identifier the shape reports as its name and ownership tag. An UPDATE is
    /// authorised by that TAG rather than by the name alone, so a shape tagged for one
    /// identifier refuses the update for another. Parameterised so a label test can
    /// present an owned label shape rather than accidentally relying on a bar's tag.
    /// </param>
    private sealed class HostShape
    {
        public HostShape(
                Excel.FillFormat? fillOverride = null,
                Excel.LineFormat? lineOverride = null,
                string primitiveId = "row-1:bar")
        {
            var fill = fillOverride ?? new Mock<Excel.FillFormat>().Object;
            var line = lineOverride ?? new Mock<Excel.LineFormat>().Object;
            Mock<Excel.ColorFormat>? foreColour = null;
            Mock<Excel.ColorFormat>? backColour = null;
            Mock<Excel.ColorFormat>? lineColour = null;

            if (fillOverride is null)
            {
                foreColour = new Mock<Excel.ColorFormat>();
                backColour = new Mock<Excel.ColorFormat>();
                var fillMock = (Mock<Excel.FillFormat>)Mock.Get(fill);
                _ = fillMock.SetupGet(f => f.ForeColor).Returns(foreColour.Object);
                _ = fillMock.SetupGet(f => f.BackColor).Returns(backColour.Object);
                _ = fillMock.SetupGet(f => f.Type).Returns(() => FillType);
                _ = fillMock.SetupGet(f => f.Pattern).Returns(() => FillPattern);
                _ = fillMock.Setup(f => f.Solid()).Callback(() =>
                {
                    FillType = MsoFillType.msoFillSolid;
                    FillCalls.Add("Solid");
                    FillOrder.Add("Solid");
                });
                _ = fillMock.Setup(f => f.Patterned(It.IsAny<MsoPatternType>()))
                    .Callback<MsoPatternType>(pattern =>
                    {
                        FillType = MsoFillType.msoFillPatterned;
                        FillPattern = pattern;
                        FillCalls.Add($"Patterned:{pattern}");
                        FillOrder.Add($"Patterned:{pattern}");
                    });
                _ = fillMock.SetupGet(f => f.Visible).Returns(() => FillVisible);
                _ = fillMock.SetupSet(f => f.Visible = It.IsAny<MsoTriState>())
                    .Callback<MsoTriState>(value => FillVisible = value);
                _ = fillMock.SetupGet(f => f.Transparency).Returns(() => FillTransparency);
                _ = fillMock.SetupSet(f => f.Transparency = It.IsAny<float>())
                    .Callback<float>(value => FillTransparency = value);
                _ = foreColour.SetupGet(c => c.RGB).Returns(() => FillRgb);
                _ = foreColour.SetupSet(c => c.RGB = It.IsAny<int>())
                    .Callback<int>(value =>
                    {
                        FillRgb = value;
                        FillOrder.Add("ForeColor");
                    });
                _ = backColour.SetupGet(c => c.RGB).Returns(() => FillBackRgb);
                _ = backColour.SetupSet(c => c.RGB = It.IsAny<int>())
                    .Callback<int>(value =>
                    {
                        FillBackRgb = value;
                        FillOrder.Add("BackColor");
                    });
            }

            if (lineOverride is null)
            {
                lineColour = new Mock<Excel.ColorFormat>();
                var lineMock = (Mock<Excel.LineFormat>)Mock.Get(line);
                _ = lineMock.SetupGet(l => l.ForeColor).Returns(lineColour.Object);
                _ = lineMock.SetupGet(l => l.Weight).Returns(() => LineWeight);
                _ = lineMock.SetupSet(l => l.Weight = It.IsAny<float>())
                    .Callback<float>(value => LineWeight = value);
                _ = lineMock.SetupGet(l => l.Visible).Returns(() => LineVisible);
                _ = lineMock.SetupSet(l => l.Visible = It.IsAny<MsoTriState>())
                    .Callback<MsoTriState>(value => LineVisible = value);
                _ = lineMock.SetupGet(l => l.DashStyle).Returns(() => LineDash);
                _ = lineMock.SetupSet(l => l.DashStyle = It.IsAny<MsoLineDashStyle>())
                    .Callback<MsoLineDashStyle>(value => LineDash = value);
                _ = lineMock.SetupGet(l => l.Transparency).Returns(() => LineTransparency);
                _ = lineMock.SetupSet(l => l.Transparency = It.IsAny<float>())
                    .Callback<float>(value => LineTransparency = value);
                _ = lineColour.SetupGet(c => c.RGB).Returns(() => LineRgb);
                _ = lineColour.SetupSet(c => c.RGB = It.IsAny<int>())
                    .Callback<int>(value => LineRgb = value);
            }

            var shape = new Mock<Excel.Shape>();
            _ = shape.SetupGet(s => s.Fill).Returns(fill);
            _ = shape.SetupGet(s => s.Line).Returns(line);
            _ = shape.SetupGet(s => s.Left).Returns(() => (float)Left);
            _ = shape.SetupSet(s => s.Left = It.IsAny<float>())
                .Callback<float>(value => { Left = value; GeometryWrites++; });
            _ = shape.SetupGet(s => s.Top).Returns(() => (float)Top);
            _ = shape.SetupSet(s => s.Top = It.IsAny<float>())
                .Callback<float>(value => { Top = value; GeometryWrites++; });
            _ = shape.SetupGet(s => s.Width).Returns(() => (float)Width);
            _ = shape.SetupSet(s => s.Width = It.IsAny<float>())
                .Callback<float>(value => { Width = value; GeometryWrites++; });
            _ = shape.SetupGet(s => s.Height).Returns(() => (float)Height);
            _ = shape.SetupSet(s => s.Height = It.IsAny<float>())
                .Callback<float>(value => { Height = value; GeometryWrites++; });
            _ = shape.SetupGet(s => s.Name).Returns(primitiveId);
            _ = shape.SetupGet(s => s.AlternativeText)
                .Returns(() => ShapeOwnershipTag.ForPrimitiveId(primitiveId));
            _ = shape.Setup(s => s.Delete()).Callback(() => Deleted = true);

            // TextFrame2 is the first member ApplyText reads, so a plain mock is
            // enough for the paths where the content write succeeds. The four
            // margin members are captured because the writer is required to zero
            // them: Excel's textbox defaults inset the text by ~7.2pt left/right
            // and ~3.6pt top/bottom, which would silently displace it from the
            // box the scene resolved.
            var frame = new Mock<Excel.TextFrame2>();
            _ = frame.SetupSet(f => f.WordWrap = It.IsAny<MsoTriState>())
                .Callback<MsoTriState>(value => WordWrap = value);
            _ = frame.SetupGet(f => f.WordWrap).Returns(() => WordWrap);
            _ = frame.SetupSet(f => f.AutoSize = It.IsAny<MsoAutoSize>())
                .Callback<MsoAutoSize>(value => AutoSize = value);
            _ = frame.SetupGet(f => f.AutoSize).Returns(() => AutoSize);
            _ = frame.SetupGet(f => f.VerticalAnchor).Returns(() => VerticalAnchor);
            _ = frame.SetupGet(f => f.MarginLeft).Returns(() => MarginLeft);
            _ = frame.SetupGet(f => f.MarginRight).Returns(() => MarginRight);
            _ = frame.SetupGet(f => f.MarginTop).Returns(() => MarginTop);
            _ = frame.SetupGet(f => f.MarginBottom).Returns(() => MarginBottom);
            _ = frame.SetupSet(f => f.MarginLeft = It.IsAny<float>())
                .Callback<float>(value => MarginLeft = value);
            _ = frame.SetupSet(f => f.MarginRight = It.IsAny<float>())
                .Callback<float>(value => MarginRight = value);
            _ = frame.SetupSet(f => f.MarginTop = It.IsAny<float>())
                .Callback<float>(value => MarginTop = value);
            _ = frame.SetupSet(f => f.MarginBottom = It.IsAny<float>())
                .Callback<float>(value => MarginBottom = value);
            _ = frame.SetupSet(f => f.VerticalAnchor = It.IsAny<MsoVerticalAnchor>())
                .Callback<MsoVerticalAnchor>(value =>
                {
                    VerticalAnchor = value;
                    VerticalAnchorWrites++;
                });
            _ = shape.SetupGet(s => s.TextFrame2).Returns(frame.Object);

            Shape = shape.Object;
        }

        public Excel.Shape Shape { get; }

        /// <summary>
        /// Makes the text-content write throw, simulating a host that refuses it.
        /// The text box is the one kind whose content is applied inside the
        /// creation call, so this is the create-path content failure the adapter
        /// has to contain. A method rather than a flag because the mock setup has
        /// to be re-applied after the shape exists, and a later Moq setup
        /// replaces an earlier one for the same member.
        /// </summary>
        public void FailTextWrite()
        {
            _failTextWrite = true;
            var mock = (Mock<Excel.Shape>)Mock.Get(Shape);
            _ = mock.SetupGet(s => s.TextFrame2)
                .Throws(new InvalidOperationException("The host refused the text."));
        }

        /// <summary>Whether FailTextWrite() has been called on this shape.</summary>
        public bool FailTextWriteCalled => _failTextWrite;

        private bool _failTextWrite;

        public List<string> FillCalls { get; } = [];

        /// <summary>
        /// Every fill write in the order the adapter made it, including the two
        /// pattern colours. <see cref="FillCalls"/> is the fill-TYPE history the
        /// existing facts pin; this list exists because the host replaces the
        /// colour pair when the type changes, so the order is a contract.
        /// </summary>
        public List<string> FillOrder { get; } = [];

        /// <summary>Clears every write counter so one fact can measure one pass.</summary>
        public void ResetWriteCounters()
        {
            FillCalls.Clear();
            FillOrder.Clear();
            GeometryWrites = 0;
            VerticalAnchorWrites = 0;
        }

        /// <summary>The live box the modelled shape reports.</summary>
        public double Left { get; private set; }

        /// <summary>The live box the modelled shape reports.</summary>
        public double Top { get; private set; }

        /// <summary>The live box the modelled shape reports.</summary>
        public double Width { get; private set; }

        /// <summary>The live box the modelled shape reports.</summary>
        public double Height { get; private set; }

        /// <summary>How many geometry members the adapter wrote.</summary>
        public int GeometryWrites { get; private set; }

        /// <summary>The string the modelled text box currently carries.</summary>
        public string Text { get; set; } = string.Empty;

        public bool Deleted { get; private set; }

        public int FillRgb { get; private set; }

        public int FillBackRgb { get; private set; }

        public float FillTransparency { get; private set; }

        public MsoTriState FillVisible { get; private set; }

        /// <summary>The live fill type the modelled shape reports.</summary>
        public MsoFillType FillType { get; private set; } = MsoFillType.msoFillSolid;

        /// <summary>The live fill pattern the modelled shape reports.</summary>
        public MsoPatternType FillPattern { get; private set; }

        public int LineRgb { get; private set; }

        public float LineWeight { get; private set; }

        public float LineTransparency { get; private set; }

        public MsoTriState LineVisible { get; private set; }

        /// <summary>The dash the writer last wrote to the host's line.</summary>
        public MsoLineDashStyle LineDash { get; private set; } = MsoLineDashStyle.msoLineSolid;

        /// <summary>The left internal margin the writer last wrote.</summary>
        public float MarginLeft { get; internal set; } = float.NaN;

        /// <summary>The right internal margin the writer last wrote.</summary>
        public float MarginRight { get; internal set; } = float.NaN;

        /// <summary>The top internal margin the writer last wrote.</summary>
        public float MarginTop { get; internal set; } = float.NaN;

        /// <summary>The bottom internal margin the writer last wrote.</summary>
        public float MarginBottom { get; internal set; } = float.NaN;

        /// <summary>The frame's word-wrap flag the live-read comparison reads back.</summary>
        public MsoTriState WordWrap { get; private set; } = MsoTriState.msoFalse;

        /// <summary>The frame's auto-size member the live-read comparison reads back.</summary>
        public MsoAutoSize AutoSize { get; private set; } = MsoAutoSize.msoAutoSizeNone;

        /// <summary>
        /// The vertical anchor the adapter last wrote, or the host default when it
        /// wrote none. Initialised to <see cref="MsoVerticalAnchor.msoAnchorTop"/>
        /// because that is what Excel reports for a textbox nobody configured - the
        /// value this suite exists to prove the adapter overrides.
        /// </summary>
        public MsoVerticalAnchor VerticalAnchor { get; set; } = MsoVerticalAnchor.msoAnchorTop;

        /// <summary>How many times the adapter wrote the vertical anchor.</summary>
        public int VerticalAnchorWrites { get; internal set; }
    }

    /// <summary>
    /// A writer whose shape creation returns the modelled host shape. No styling
    /// seam is overridden, so the real <c>ApplyStyle</c> runs.
    /// </summary>
    /// <param name="host">The modelled host shape to return from the creation seam.</param>
    /// <param name="shapeAlreadyExists">
    /// Whether the lookup seam reports the shape as already present. <c>Create</c>
    /// needs it absent (otherwise it correctly refuses <c>AlreadyExists</c>);
    /// <c>Update</c> needs it present.
    /// </param>
    private sealed class StyleWriter(HostShape host, bool shapeAlreadyExists = false)
        : ExcelShapeWriter(ActiveApplication(), new ClearGuard())
    {
        /// <summary>The ownership members stamped, one entry per stamp.</summary>
        public List<string> OwnershipStamps { get; } = [];

        internal override Excel._Worksheet? FindGanttWorksheet(Excel.Sheets sheets) =>
            new Mock<Excel._Worksheet>().Object;

        internal override Excel.Shapes? GetShapes(Excel._Worksheet sheet) =>
            new Mock<Excel.Shapes>().Object;

        internal override Excel.Shape? AddShape(Excel.Shapes shapes, OfficeShapeRequest request) =>
            host.Shape;

        internal override Excel.Shape? FindShapeByName(Excel.Shapes shapes, string name) =>
            shapeAlreadyExists ? host.Shape : null;

        internal override void ApplyOwnershipStamp(Excel.Shape shape, string primitiveId)
        {
            OwnershipStamps.Add(primitiveId);
            base.ApplyOwnershipStamp(shape, primitiveId);
        }
    }

    /// <summary>
    /// A writer whose text box is created through the real <c>AddShape</c>, so
    /// the content write genuinely happens inside the creation call. Overriding
    /// <c>AddShape</c> to return the host shape directly, as
    /// <see cref="StyleWriter"/> does for the styling paths, would skip exactly
    /// the sequence under test.
    /// </summary>
    /// <param name="host">The modelled host shape the host hands back.</param>
    private sealed class TextBoxWriter : ExcelShapeWriter
    {
        private readonly Mock<Excel.Shapes> _shapes = new();
        private readonly bool _shapeAlreadyExists;
        private readonly HostShape _host;

        /// <summary>Initialises a writer whose host hands back the modelled shape.</summary>
        /// <param name="host">The shape <c>AddTextbox</c> returns.</param>
        /// <param name="shapeAlreadyExists">
        /// When true the shape lookup resolves the modelled shape, so the update path
        /// runs against it. Same flag <see cref="StyleWriter"/> takes, so a refresh that
        /// reconciles an existing text box in place is expressible here too.
        /// </param>
        internal TextBoxWriter(HostShape host, bool shapeAlreadyExists = false)
            : base(ActiveApplication(), new ClearGuard())
        {
            _shapeAlreadyExists = shapeAlreadyExists;
            _host = host;

            _ = _shapes.Setup(s => s.AddTextbox(
                    It.IsAny<MsoTextOrientation>(),
                    It.IsAny<float>(),
                    It.IsAny<float>(),
                    It.IsAny<float>(),
                    It.IsAny<float>()))
                .Returns(host.Shape);

            if (shapeAlreadyExists)
            {
                _ = _shapes.Setup(s => s.Item(It.IsAny<object>())).Returns(host.Shape);
            }
        }

        /// <summary>The ownership members stamped, one entry per stamp.</summary>
        public List<string> OwnershipStamps { get; } = [];

        internal override Excel._Worksheet? FindGanttWorksheet(Excel.Sheets sheets) =>
            new Mock<Excel._Worksheet>().Object;

        internal override Excel.Shapes? GetShapes(Excel._Worksheet sheet) => _shapes.Object;

        /// <summary>
        /// Resolves the modelled shape only when the test asked for an existing one, so
        /// the update path is reachable here exactly as it is in <see cref="StyleWriter"/>.
        /// </summary>
        internal override Excel.Shape? FindShapeByName(Excel.Shapes shapes, string name) =>
            _shapeAlreadyExists ? _host.Shape : null;

        internal override void ApplyOwnershipStamp(Excel.Shape shape, string primitiveId)
        {
            OwnershipStamps.Add(primitiveId);
            base.ApplyOwnershipStamp(shape, primitiveId);
        }

        /// <summary>
        /// Overrides the base <c>ApplyText</c> to avoid the COM <c>TextFrame2</c>
        /// members that Castle DynamicProxy cannot proxy (<c>WordWrap</c>,
        /// <c>AutoSize</c>). The modelled host records the writes directly, mirroring
        /// the base method's margin rule (left = the scene's resolved inset, the rest 0).
        /// </summary>
        internal override void ApplyText(Excel.Shape shape, OfficeShapeRequest request)
        {
            if (_host.FailTextWriteCalled)
                throw new InvalidOperationException("The host refused the text.");
            _host.Text = request.Text ?? string.Empty;
            _host.VerticalAnchor = MsoVerticalAnchor.msoAnchorMiddle;
            _host.VerticalAnchorWrites++;
            _host.MarginLeft = (float)request.LeftInsetPt;
            _host.MarginRight = 0;
            _host.MarginTop = 0;
            _host.MarginBottom = 0;
        }

        /// <summary>
        /// Models the live-read comparison without touching the COM members Castle cannot
        /// proxy (<c>WordWrap</c>, <c>AutoSize</c>).
        /// </summary>
        internal override bool TextFormattingMatches(Excel.Shape shape, OfficeShapeRequest request) =>
            _host.VerticalAnchor == MsoVerticalAnchor.msoAnchorMiddle
            && _host.MarginLeft == (float)request.LeftInsetPt
            && _host.MarginRight == 0
            && _host.MarginTop == 0
            && _host.MarginBottom == 0;

        /// <summary>Compares the modelled string, so a converged pass is expressible.</summary>
        internal override bool TextMatches(Excel.Shape shape, string? expected) =>
            string.Equals(_host.Text, expected ?? string.Empty, StringComparison.Ordinal);
    }

    private sealed class ClearGuard : IWorksheetProtectionGuard
    {
        public ProtectionGuardOutcome Query() => ProtectionGuardOutcome.NotProtected;

        public ProtectionGuardOutcome QueryTarget(object? target) => ProtectionGuardOutcome.NotProtected;
    }

    /// <summary>
    /// A minimal application the adapter can resolve a workbook from. The writer
    /// refuses with <c>NoActiveWorkbook</c> before it reaches any seam when there
    /// is none, so the styling paths under test need a resolvable one.
    /// </summary>
    private static object ActiveApplication()
    {
        var workbook = new Mock<Excel.Workbook>();
        _ = workbook.Setup(w => w.Sheets).Returns(new Mock<Excel.Sheets>().Object);
        var application = new Mock<Excel.Application>();
        _ = application.Setup(a => a.ActiveWorkbook).Returns(workbook.Object);
        return application.Object;
    }

    /// <summary>
    /// A label box carries no internal margin, so its text starts exactly where the
    /// scene placed the box.
    /// </summary>
    /// <remarks>
    /// The scene resolves label bounds and the renderer must consume them without
    /// re-measuring. Excel's text box defaults inset its text by roughly 7.2pt
    /// left/right and 3.6pt top/bottom; left unwritten, a Right-anchored label began
    /// visibly right of the bar it labels and a Left-anchored one stopped short of
    /// it, which is the same silent re-layout as letting the box auto-size.
    /// <see cref="ExcelShapeWriter.ApplyText"/> already disables word wrap and auto
    /// size for this reason; the margins are the third member of that same rule.
    /// </remarks>
    [Fact]
    public void Creating_a_label_zeroes_every_internal_margin()
    {
        var host = new HostShape();
        var writer = new TextBoxWriter(host);

        ShapeWriteOutcome outcome = writer.Create(new OfficeShapeRequest(
            "row-1:label",
            OfficeShapeKind.TextBox,
            new OfficeShapeGeometry(Bounds: new RectD(40, 60, 80, 18)),
            ZLayer.Label,
            Text: "abc",
            TextColour: ColourHex.Parse("#000000")));

        Assert.True(outcome.Succeeded, outcome.Refusal?.ToString());

        // Each margin is seeded to NaN, so "not written" and "written as zero" are
        // distinguishable. Asserting against 0 alone would pass against the default.
        Assert.False(float.IsNaN(host.MarginLeft));
        Assert.False(float.IsNaN(host.MarginRight));
        Assert.False(float.IsNaN(host.MarginTop));
        Assert.False(float.IsNaN(host.MarginBottom));

        Assert.Equal(0f, host.MarginLeft);
        Assert.Equal(0f, host.MarginRight);
        Assert.Equal(0f, host.MarginTop);
        Assert.Equal(0f, host.MarginBottom);
    }

    /// <summary>
    /// The scene's resolved left inset is written as the text frame's left margin, so a
    /// grouped child's copied Description cell starts indented like the worksheet cell
    /// (owner report 2026-11-19).
    /// </summary>
    [Fact]
    public void A_text_request_with_a_left_inset_writes_it_as_the_frame_left_margin()
    {
        var host = new HostShape();
        var writer = new TextBoxWriter(host);

        ShapeWriteOutcome outcome = writer.Create(new OfficeShapeRequest(
            "row-1:child",
            OfficeShapeKind.TextBox,
            new OfficeShapeGeometry(Bounds: new RectD(40, 60, 80, 18)),
            ZLayer.Label,
            Text: "Child",
            TextColour: ColourHex.Parse("#000000"),
            LeftInsetPt: 6));

        Assert.True(outcome.Succeeded, outcome.Refusal?.ToString());
        Assert.Equal(6f, host.MarginLeft);

        // The other three margins stay zero: only the indent is a scene value.
        Assert.Equal(0f, host.MarginRight);
        Assert.Equal(0f, host.MarginTop);
        Assert.Equal(0f, host.MarginBottom);
    }

    /// <summary>
    /// A label is written with the text vertically centred in the box the scene
    /// resolved, which entity guide section 22 requires at every label position.
    /// </summary>
    /// <remarks>
    /// <para>
    /// <b>Found live, not reasoned out.</b> In an F5 session on 2026-10-04 every label
    /// sat at the TOP of its bar. <c>VerticalAnchor</c> was written nowhere in
    /// <c>src/</c>, so Excel used its own default of
    /// <see cref="MsoVerticalAnchor.msoAnchorTop"/>, and nothing in the suite could see
    /// it: no test drove the text-content path far enough to read the anchor back.
    /// </para>
    /// <para>
    /// The write counter is what makes the test non-vacuous. The property is seeded to
    /// the host default, so asserting the value alone could not distinguish "the
    /// adapter wrote Middle" from "the mock never moved and still reads its own
    /// default" — except that the default happens to be Top, so the value assertion
    /// would fail anyway. The counter additionally pins that it is written exactly
    /// once rather than repeatedly.
    /// </para>
    /// </remarks>
    [Fact]
    public void Creating_a_label_writes_the_text_vertically_centred()
    {
        var host = new HostShape();
        var writer = new TextBoxWriter(host);

        ShapeWriteOutcome outcome = writer.Create(new OfficeShapeRequest(
            "row-1:label",
            OfficeShapeKind.TextBox,
            new OfficeShapeGeometry(Bounds: new RectD(40, 60, 80, 18)),
            ZLayer.Label,
            Text: "abc",
            TextColour: ColourHex.Parse("#000000")));

        Assert.True(outcome.Succeeded, outcome.Refusal?.ToString());

        Assert.Equal(MsoVerticalAnchor.msoAnchorMiddle, host.VerticalAnchor);
        Assert.Equal(1, host.VerticalAnchorWrites);
    }

    /// <summary>
    /// An update re-applies the vertical anchor, so a reused shape cannot drift back to
    /// the host default.
    /// </summary>
    /// <remarks>
    /// The counterweight to the create-path assertion. Refresh RECONCILES rather than
    /// recreating: most shapes are updated in place, so an anchor applied only on
    /// Create would never reach a shape that already existed. This is the same
    /// staleness class the colour and width tests below already cover for other members.
    /// </remarks>
    [Fact]
    public void Updating_a_label_rewrites_the_vertical_anchor()
    {
        var host = new HostShape(primitiveId: "row-1:label");
        var writer = new TextBoxWriter(host, shapeAlreadyExists: true);
        host.VerticalAnchor = MsoVerticalAnchor.msoAnchorBottom;

        ShapeWriteOutcome outcome = writer.Update(new OfficeShapeRequest(
            "row-1:label",
            OfficeShapeKind.TextBox,
            new OfficeShapeGeometry(Bounds: new RectD(40, 60, 80, 18)),
            ZLayer.Label,
            Text: "abc",
            TextColour: ColourHex.Parse("#000000")));

        Assert.True(outcome.Succeeded, outcome.Refusal?.ToString());
        Assert.Equal(MsoVerticalAnchor.msoAnchorMiddle, host.VerticalAnchor);
    }

    /// <summary>
    /// The read-back verification: a shape whose live style and box already match the
    /// request pays reads and no writes. This is the converged case the live trace says
    /// dominates a manual refresh (ADR-0054 amendment 2026-11-20).
    /// </summary>
    [Fact]
    public void A_converged_shape_rewrites_neither_style_nor_geometry()
    {
        var host = new HostShape();
        var writer = new StyleWriter(host, shapeAlreadyExists: true);
        OfficeShapeRequest request = Request(fill: "#92D050", stroke: "#548235", width: 0.75);

        Assert.True(writer.Update(request).Succeeded);
        host.ResetWriteCounters();

        Assert.True(writer.Update(request).Succeeded);
        Assert.Empty(host.FillCalls);
        Assert.Equal(0, host.GeometryWrites);
    }

    /// <summary>
    /// The typography and string halves of the same verification, for a label.
    /// </summary>
    [Fact]
    public void A_converged_label_rewrites_neither_typography_nor_text()
    {
        var host = new HostShape(primitiveId: "row-1:label");
        var writer = new TextBoxWriter(host, shapeAlreadyExists: true);
        OfficeShapeRequest request = new(
            "row-1:label",
            OfficeShapeKind.TextBox,
            new OfficeShapeGeometry(Bounds: new RectD(40, 60, 80, 18)),
            ZLayer.Label,
            Text: "abc");

        Assert.True(writer.Update(request).Succeeded);
        host.ResetWriteCounters();

        Assert.True(writer.Update(request).Succeeded);
        Assert.Equal(0, host.VerticalAnchorWrites);
        Assert.Equal(0, host.GeometryWrites);
    }

    /// <summary>
    /// A label is not painted: no fill, and no border even when its style names one.
    /// </summary>
    [Fact]
    public void Creating_a_label_writes_no_fill_and_no_border()
    {
        var host = new HostShape();
        var writer = new TextBoxWriter(host);

        // A fill AND a stroke are named deliberately: a named style may legitimately
        // carry either, and neither may put paint on a label box.
        ShapeWriteOutcome outcome = writer.Create(new OfficeShapeRequest(
            "row-1:label",
            OfficeShapeKind.TextBox,
            new OfficeShapeGeometry(Bounds: new RectD(40, 60, 80, 18)),
            ZLayer.Label,
            FillColour: ColourHex.Parse("#000000"),
            StrokeColour: ColourHex.Parse("#FF0000"),
            LineWidthPt: 1,
            Text: "abc"));

        Assert.True(outcome.Succeeded, outcome.Refusal?.ToString());

        Assert.Equal(MsoTriState.msoFalse, host.FillVisible);
        Assert.Equal(0, host.FillRgb);
        Assert.Equal(MsoTriState.msoFalse, host.LineVisible);
        Assert.Equal(0, host.LineRgb);
    }

    [Fact]
    public void A_dashed_style_reaches_the_host_with_its_dash()
    {
        var host = new HostShape();
        var writer = new StyleWriter(host);

        ShapeWriteOutcome outcome = writer.Create(Request(
            fill: "#92D050",
            stroke: "#548235",
            width: 0.75,
            dash: GanttStrokeDash.Dash));

        Assert.True(outcome.Succeeded, outcome.Refusal?.ToString());
        Assert.Equal(MsoLineDashStyle.msoLineDash, host.LineDash);
    }

    [Fact]
    public void A_solid_style_reaches_the_host_with_a_solid_line()
    {
        // The dash is written explicitly, not left alone: the host keeps
        // whichever dash it last had, so a style that resolved to Solid must
        // say so rather than inherit a previous dash.
        var host = new HostShape();
        var writer = new StyleWriter(host);

        ShapeWriteOutcome outcome = writer.Create(Request(
            fill: "#92D050",
            stroke: "#548235",
            width: 0.75));

        Assert.True(outcome.Succeeded, outcome.Refusal?.ToString());
        Assert.Equal(MsoLineDashStyle.msoLineSolid, host.LineDash);
    }

    [Fact]
    public void Every_dash_pattern_maps_to_a_host_member()
    {
        foreach (GanttStrokeDash dash in Enum.GetValues<GanttStrokeDash>())
        {
            MsoLineDashStyle mapped = ExcelShapeWriter.MapDashStyle(dash);
            Assert.True(
                Enum.IsDefined(mapped),
                $"Dash '{dash}' mapped to an undefined host member.");
        }
    }

    [Fact]
    public void An_undefined_dash_pattern_is_refused_rather_than_substituted()
    {
        // The mapping is closed: an unmapped dash is a contract fault, so it
        // throws rather than silently drawing a different line.
        Assert.Throws<ArgumentOutOfRangeException>(
            () => ExcelShapeWriter.MapDashStyle((GanttStrokeDash)99));
    }


    [Fact]
    public void Creating_a_planned_activity_writes_its_fill_outline_and_width_to_the_host()
    {
        var host = new HostShape();
        var writer = new StyleWriter(host);

        // Section 13's default style, transcribed from the guide's token table.
        ShapeWriteOutcome outcome = writer.Create(Request(
            fill: "#92D050",
            stroke: "#548235",
            width: 0.75));

        Assert.True(outcome.Succeeded, outcome.Refusal?.ToString());
        Assert.Equal(0x50D092, host.FillRgb);
        Assert.Equal(0x358254, host.LineRgb);
        Assert.Equal(0.75f, host.LineWeight);
        Assert.Equal(MsoTriState.msoTrue, host.FillVisible);
        Assert.Equal(MsoTriState.msoTrue, host.LineVisible);
        Assert.Equal("Solid", Assert.Single(host.FillCalls));
    }

    [Fact]
    public void Creating_a_critical_interval_writes_the_critical_stroke_at_its_token_width()
    {
        var host = new HostShape();
        var writer = new StyleWriter(host);

        // Section 16: solid CriticalStroke, CriticalLinePt thick, and no fill.
        ShapeWriteOutcome outcome = writer.Create(Request(
            fill: null,
            stroke: "#FF0000",
            width: 2.25,
            kind: OfficeShapeKind.Line));

        Assert.True(outcome.Succeeded, outcome.Refusal?.ToString());
        Assert.Equal(0x0000FF, host.LineRgb);
        Assert.Equal(2.25f, host.LineWeight);
        Assert.Equal(MsoTriState.msoFalse, host.FillVisible);
    }

    [Fact]
    public void A_procurement_activity_asks_the_host_for_the_diagonal_pattern()
    {
        var host = new HostShape();
        var writer = new StyleWriter(host);

        ShapeWriteOutcome outcome = writer.Create(Request(
            fill: "#00B0F0",
            stroke: "#0070C0",
            width: 0.75,
            hatch: GanttHatchPattern.ForwardDiagonal));

        Assert.True(outcome.Succeeded, outcome.Refusal?.ToString());
        Assert.Equal("Patterned:msoPatternLightDownwardDiagonal", Assert.Single(host.FillCalls));

        // The family colours survive; the pattern only changes how the fill draws.
        Assert.Equal(0xF0B000, host.FillRgb);
        Assert.Equal(0xC07000, host.LineRgb);
    }

    [Fact]
    public void The_pattern_type_is_written_before_the_two_pattern_colours()
    {
        // Live report 2026-11-28: the copy-editable shapes drew the hatch in the
        // host's default colours while the PNG drew the style's. Switching the
        // fill type replaces the colour pair, so a colour written first is not
        // what the host draws — and the read-back comparison then saw the stored
        // values, so no later pass repaired the shape. The type must come first.
        var host = new HostShape();
        var writer = new StyleWriter(host);

        ShapeWriteOutcome outcome = writer.Create(Request(
            fill: "#FFC000",
            stroke: "#0070C0",
            width: 0.75,
            hatch: GanttHatchPattern.ForwardDiagonal,
            hatchBackground: "#FFFFFF"));

        Assert.True(outcome.Succeeded, outcome.Refusal?.ToString());
        Assert.Equal("Patterned:msoPatternLightDownwardDiagonal", host.FillOrder[0]);
        Assert.Contains("ForeColor", host.FillOrder);
        Assert.Contains("BackColor", host.FillOrder);
        Assert.Equal(0x00C0FF, host.FillRgb);
        Assert.Equal(0xFFFFFF, host.FillBackRgb);
    }

    [Fact]
    public void A_shape_with_no_resolved_fill_is_switched_off_rather_than_left_at_the_host_default()
    {
        var host = new HostShape();
        var writer = new StyleWriter(host);

        // A spacer: section 11 draws no fill. The host would otherwise apply its
        // own default fill, and "no fill resolved" has to be able to mean "no fill".
        ShapeWriteOutcome outcome = writer.Create(Request(fill: null, stroke: null));

        Assert.True(outcome.Succeeded, outcome.Refusal?.ToString());
        Assert.Equal(MsoTriState.msoFalse, host.FillVisible);
        Assert.Equal(MsoTriState.msoFalse, host.LineVisible);
    }

    [Fact]
    public void An_explicit_alpha_token_reaches_the_host_as_a_transparency_value()
    {
        var host = new HostShape();
        var writer = new StyleWriter(host);

        ShapeWriteOutcome outcome = writer.Create(Request(fill: "#92D05080", stroke: null));

        Assert.True(outcome.Succeeded, outcome.Refusal?.ToString());
        Assert.Equal(1f - (128f / 255f), host.FillTransparency, 5);
    }

    [Fact]
    public void An_opaque_token_writes_zero_transparency_rather_than_leaving_the_host_value()
    {
        var host = new HostShape();
        var writer = new StyleWriter(host);

        writer.Create(Request(fill: "#92D050", stroke: "#548235", width: 0.75));

        Assert.Equal(0f, host.FillTransparency);
        Assert.Equal(0f, host.LineTransparency);
    }

    [Fact]
    public void An_update_reapplies_a_changed_colour_rather_than_only_moving_the_shape()
    {
        var host = new HostShape();
        var writer = new StyleWriter(host, shapeAlreadyExists: true);

        // The staleness class R4.4 closed for text and R4.6 closes for style: a
        // refresh that changed only a colour must not leave the old one behind.
        ShapeWriteOutcome outcome = writer.Update(Request(
            id: "row-1:bar",
            fill: "#00B050",
            stroke: "#006100",
            width: 0.75));

        Assert.True(outcome.Succeeded, outcome.Refusal?.ToString());
        Assert.Equal(0x50B000, host.FillRgb);
        Assert.Equal(0x006100, host.LineRgb);
    }

    [Fact]
    public void An_update_reapplies_a_changed_width_and_hatch()
    {
        var host = new HostShape();
        var writer = new StyleWriter(host, shapeAlreadyExists: true);

        ShapeWriteOutcome outcome = writer.Update(Request(
            id: "row-1:bar",
            fill: "#00B0F0",
            stroke: "#0070C0",
            width: 2.25,
            hatch: GanttHatchPattern.Cross));

        Assert.True(outcome.Succeeded, outcome.Refusal?.ToString());
        Assert.Equal(2.25f, host.LineWeight);
        Assert.Equal("Patterned:msoPatternDiagonalCross", Assert.Single(host.FillCalls));
    }

    [Fact]
    public void A_milestone_diamond_reaches_the_host_with_its_own_subtype_colours()
    {
        var host = new HostShape();
        var writer = new StyleWriter(host);

        // Section 21's critical milestone: CriticalStroke fill, CriticalOutline
        // stroke. Without the mapping this renders in the host's accent colour,
        // which erases the planned/actual/baseline/critical distinction entirely.
        ShapeWriteOutcome outcome = writer.Create(Request(
            id: "row-1:bar",
            fill: "#FF0000",
            stroke: "#C00000",
            width: 0.75,
            kind: OfficeShapeKind.Diamond,
            points: true));

        Assert.True(outcome.Succeeded, outcome.Refusal?.ToString());
        Assert.Equal(0x0000FF, host.FillRgb);
        Assert.Equal(0x0000C0, host.LineRgb);
    }

    [Fact]
    public void A_host_that_refuses_the_style_write_leaves_no_orphaned_shape()
    {
        // The same reasoning as the ownership stamp: a shape the caller is told
        // was not created must not remain on the sheet. The adapter discards it
        // and Create still reports the typed refusal the caller acts on.
        var fill = new Mock<Excel.FillFormat>();
        _ = fill.SetupGet(f => f.ForeColor)
            .Throws(new InvalidOperationException("The host refused the fill."));
        var host = new HostShape(fill.Object);
        var writer = new StyleWriter(host);

        ShapeWriteOutcome outcome = writer.Create(Request(fill: "#92D050", stroke: "#548235", width: 0.75));

        Assert.True(host.Deleted);
        Assert.Equal(ShapeWriteRefusal.HostRejected, outcome.Refusal);
    }

    [Fact]
    public void A_style_that_could_not_be_written_is_never_stamped_with_ownership()
    {
        // The discard alone is not enough. If Create carried on to stamp the
        // ownership members, it would write Name and AlternativeText onto a shape
        // that is no longer on the sheet - a write that either throws (surfacing
        // as a second, misleading refusal) or succeeds and reports Ok for a shape
        // that does not exist. So the failed style write must end the create, and
        // the stamp must never be attempted.
        var fill = new Mock<Excel.FillFormat>();
        _ = fill.SetupGet(f => f.ForeColor)
            .Throws(new InvalidOperationException("The host refused the fill."));
        var host = new HostShape(fill.Object);
        var writer = new StyleWriter(host);

        ShapeWriteOutcome outcome = writer.Create(Request(fill: "#92D050", stroke: "#548235", width: 0.75));

        Assert.False(outcome.Succeeded);
        Assert.Equal(ShapeWriteRefusal.HostRejected, outcome.Refusal);
        // The seam records the stamp; an empty list is what proves it was skipped
        // rather than merely not observed.
        Assert.Empty(writer.OwnershipStamps);
    }

    [Fact]
    public void A_host_that_refuses_the_text_write_leaves_no_untagged_text_box()
    {
        // A text box is the one kind whose content is written inside AddShape,
        // before Create has any handle on the shape. A throwing ApplyText there
        // used to escape as an unhandled COM error and leave an untagged text box
        // on the sheet that nothing could ever update or remove. Create must
        // discard it and report the same typed refusal it uses for every other
        // create failure.
        var host = new HostShape();
        host.FailTextWrite();

        var writer = new TextBoxWriter(host);

        ShapeWriteOutcome outcome = writer.Create(TextBoxRequest());

        Assert.Equal(ShapeWriteRefusal.HostRejected, outcome.Refusal);
        Assert.True(host.Deleted, "The unowned text box must be discarded.");
        Assert.Empty(writer.OwnershipStamps);
    }

    [Fact]
    public void A_solid_fill_asks_the_host_for_solid_even_when_the_shape_is_reused_from_a_hatch()
    {
        // The host keeps whichever fill type it last had, so an update that
        // removes the hatch must restore a solid fill explicitly. Without the
        // Solid() branch the colour would be written and the hatch would remain.
        var host = new HostShape();
        var writer = new StyleWriter(host, shapeAlreadyExists: true);

        writer.Update(Request(
            id: "row-1:bar",
            fill: "#00B0F0",
            stroke: "#0070C0",
            width: 0.75,
            hatch: GanttHatchPattern.ForwardDiagonal));
        Assert.Equal("Patterned:msoPatternLightDownwardDiagonal", Assert.Single(host.FillCalls));

        var second = new HostShape();
        var secondWriter = new StyleWriter(second, shapeAlreadyExists: true);
        secondWriter.Update(Request(
            id: "row-1:bar",
            fill: "#00B0F0",
            stroke: "#0070C0",
            width: 0.75,
            hatch: GanttHatchPattern.None));

        Assert.Equal("Solid", Assert.Single(second.FillCalls));
    }

    private static OfficeShapeRequest TextBoxRequest() =>
        new(
            "row-1:label",
            OfficeShapeKind.TextBox,
            new OfficeShapeGeometry(Bounds: new RectD(10, 20, 100, 30)),
            ZLayer.Label,
            Text: "Site survey");

    private static OfficeShapeRequest Request(
        string id = "row-1:bar",
        string? fill = null,
        string? stroke = null,
        double? width = null,
        GanttHatchPattern hatch = GanttHatchPattern.None,
        OfficeShapeKind kind = OfficeShapeKind.Rectangle,
        bool points = false,
        GanttStrokeDash dash = GanttStrokeDash.Solid,
        string? hatchBackground = null) =>
        new(
            id,
            kind,
            points
                ? new OfficeShapeGeometry(
                    Bounds: new RectD(10, 20, 8, 8),
                    Points:
                    [
                        new PointD(14, 20),
                        new PointD(18, 24),
                        new PointD(14, 28),
                        new PointD(10, 24),
                    ])
                : kind == OfficeShapeKind.Line
                    ? new OfficeShapeGeometry(From: new PointD(10, 20), To: new PointD(10, 50))
                    : new OfficeShapeGeometry(Bounds: new RectD(10, 20, 100, 30)),
            ZLayer.ActivityBody,
            FillColour: fill is null ? null : ColourHex.Parse(fill),
            StrokeColour: stroke is null ? null : ColourHex.Parse(stroke),
            LineWidthPt: width,
            HatchPattern: hatch,
            StrokeDash: dash,
            HatchBackgroundColour: hatchBackground is null ? null : ColourHex.Parse(hatchBackground));
}

