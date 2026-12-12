using GanttCreator.Core.Export;
using GanttCreator.Core.Scene;

namespace GanttCreator.Core.Tests.Scene;

/// <summary>
/// CR11 host-free slice (ARCHITECTURE §3): the four-output fidelity comparison's
/// host-free half. One panel-bearing fixture scene is composed under the Raster and
/// EditableExport profiles — the two profiles behind the PNG golden baselines and the
/// editable/PowerPoint compositions — and compared per primitive under the §3.2
/// test-only tolerances: scene-to-scene geometry exact (<see cref="GeometryMath.Epsilon"/>),
/// z-order sequence exact, colours/text exact. The live Excel and PowerPoint read-backs
/// run only on the <c>runner-primary</c> supported row under <c>verify-office.ps1</c>;
/// the PNG byte/density arm is the existing golden suite. Production
/// <c>PowerPointPasteValidator</c> stays structural and is not broadened here.
/// </summary>
public sealed class CrossRendererFidelityTests
{
    [Fact]
    public void The_acceptance_tolerances_reuse_the_existing_constants()
    {
        // ARCH §3.2: no new numeric tolerance is invented. The production paste
        // expectation defaults to the repository constant itself (not a duplicated
        // literal), and the host-resize tolerance stays the wider of the two, as
        // HostOwnedGeometry's remarks require.
        PowerPointPasteExpectation expectation = new(ExpectedChildCount: 1, ExpectedWidthPt: 100, ExpectedHeightPt: 50);
        Assert.Equal(HostOwnedGeometry.GeometryMatchTolerancePt, expectation.TolerancePt);
        Assert.True(double.IsFinite(HostOwnedGeometry.GeometryMatchTolerancePt) && HostOwnedGeometry.GeometryMatchTolerancePt > 0);
        Assert.True(double.IsFinite(HostOwnedGeometry.HostResizeTolerancePt) && HostOwnedGeometry.HostResizeTolerancePt > 0);
        Assert.True(HostOwnedGeometry.GeometryMatchTolerancePt < HostOwnedGeometry.HostResizeTolerancePt);
    }

    [Fact]
    public void The_comparison_helper_rejects_geometry_beyond_the_production_tolerance()
    {
        RectD expected = new(0, 0, 100, 50);
        RectD withinMatch = new(HostOwnedGeometry.GeometryMatchTolerancePt / 2, 0, 100, 50);
        RectD beyondMatch = new(HostOwnedGeometry.HostResizeTolerancePt, 0, 100, 50);

        Assert.True(WithinTolerance(expected, withinMatch, HostOwnedGeometry.GeometryMatchTolerancePt));
        Assert.False(WithinTolerance(expected, beyondMatch, HostOwnedGeometry.GeometryMatchTolerancePt));
        Assert.True(WithinTolerance(expected, beyondMatch, HostOwnedGeometry.HostResizeTolerancePt));
        _ = Assert.ThrowsAny<Xunit.Sdk.XunitException>(
            () => AssertWithinEpsilon(expected, beyondMatch, "probe"));
    }

    [Fact]
    public void The_raster_and_editable_outputs_match_per_primitive_within_tolerance()
    {
        SceneBuildRequest request = SceneBuilderTests.BuildRequest(withPanel: true);
        GanttScene raster = Build(request);
        GanttScene editable = Build(request with { Profile = SceneCompositionProfile.EditableExport });

        // Non-vacuity: the panel-bearing fixture really carries panel primitives, so the
        // comparison covers the panel family ARCH §3.1 requires.
        Assert.Contains(raster.Primitives, primitive => primitive.PrimitiveId.Contains("panel-cell:", StringComparison.Ordinal));

        Assert.Equal(raster.Primitives.Count, editable.Primitives.Count);

        // Z-order: exact sequence equality with the scene BackToFront order, no tolerance.
        Assert.Equal(
            [.. raster.Primitives.Select(primitive => primitive.PrimitiveId)],
            [.. editable.Primitives.Select(primitive => primitive.PrimitiveId)]);

        Dictionary<string, ScenePrimitive> editableById =
            editable.Primitives.ToDictionary(primitive => primitive.PrimitiveId, StringComparer.Ordinal);
        foreach (ScenePrimitive expected in raster.Primitives)
        {
            ScenePrimitive actual = editableById[expected.PrimitiveId];
            Assert.Equal(expected.GetType(), actual.GetType());
            AssertWithinEpsilon(BoundsOf(expected), BoundsOf(actual), expected.PrimitiveId);
            Assert.Equal(StyleOf(expected)?.FillColour, StyleOf(actual)?.FillColour);
            Assert.Equal(StyleOf(expected)?.StrokeColour, StyleOf(actual)?.StrokeColour);
            if (expected is SceneText expectedText && actual is SceneText actualText)
            {
                Assert.Equal(expectedText.Text, actualText.Text);
            }
        }
    }

    private static GanttScene Build(SceneBuildRequest request)
    {
        SceneBuildOutcome outcome = SceneBuilder.TryBuild(request);
        Assert.True(outcome.Succeeded, "Fidelity build refused: " + outcome.Refusal);
        return outcome.Result!.Scene;
    }

    private static RectD BoundsOf(ScenePrimitive primitive) => primitive switch
    {
        SceneRect rect => rect.Bounds,
        SceneText text => text.TextBounds,
        ScenePolygon polygon => PolygonBounds(polygon),
        SceneLine line => new RectD(
            Math.Min(line.From.X, line.To.X),
            Math.Min(line.From.Y, line.To.Y),
            Math.Abs(line.To.X - line.From.X),
            Math.Abs(line.To.Y - line.From.Y)),
        _ => throw new InvalidOperationException("Unexpected primitive kind: " + primitive.GetType().Name),
    };

    private static RectD PolygonBounds(ScenePolygon polygon)
    {
        double left = polygon.Points.Min(point => point.X);
        double top = polygon.Points.Min(point => point.Y);
        return new RectD(
            left,
            top,
            polygon.Points.Max(point => point.X) - left,
            polygon.Points.Max(point => point.Y) - top);
    }

    private static SceneStyle? StyleOf(ScenePrimitive primitive) => primitive switch
    {
        SceneRect rect => rect.Style,
        SceneText text => text.Style,
        ScenePolygon polygon => polygon.Style,
        SceneLine line => line.Style,
        _ => null,
    };

    private static bool WithinTolerance(RectD expected, RectD actual, double tolerancePt) =>
        Math.Abs(expected.Left - actual.Left) <= tolerancePt
        && Math.Abs(expected.Top - actual.Top) <= tolerancePt
        && Math.Abs(expected.Width - actual.Width) <= tolerancePt
        && Math.Abs(expected.Height - actual.Height) <= tolerancePt;

    private static void AssertWithinEpsilon(RectD expected, RectD actual, string primitiveId)
    {
        Assert.True(
            WithinTolerance(expected, actual, GeometryMath.Epsilon),
            $"Primitive '{primitiveId}' bounds differ beyond scene-to-scene epsilon: "
            + $"expected {expected}, actual {actual}.");
    }
}
