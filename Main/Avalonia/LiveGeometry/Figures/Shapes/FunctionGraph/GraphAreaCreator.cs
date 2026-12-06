using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Linq;
using Avalonia;
using Avalonia.Controls.Shapes;

namespace LiveGeometry;

/// <summary>
/// Area under graph (<see cref="GraphArea"/>): a click on a graph, then where the area starts
/// and where it ends - a point there is, a point on a figure, or else a new point on the
/// x-axis under the click, since only its X counts. A click on a second graph before the
/// first end makes the area between the two. From the first end on, the area follows the
/// cursor.
/// </summary>
[Category(BehaviorCategories.Coordinates)]
[Order(2)]
public class GraphAreaCreator : FigureCreator
{
    IReadOnlyList<FunctionGraph> Graphs => FoundDependencies.OfType<FunctionGraph>().ToList();

    // the clicked ends, and the point following the cursor
    int PointCount => FoundDependencies.Count(found => found is IPoint);

    protected override DependencyList InitExpectedDependencies()
    {
        // not used: the steps are a graph, maybe a second one, then two points (GetExpectedDependencyType)
        return null;
    }

    protected override Type GetExpectedDependencyType()
    {
        if (TempPoint != null)
        {
            return typeof(IPoint);
        }

        if (Graphs.Count == 0)
        {
            return typeof(FunctionGraph);
        }

        return PointCount < 2 ? typeof(IPoint) : null;
    }

    /// <summary>Both ends, the second the point following the cursor: the area can be shown</summary>
    protected override bool CanCreateTempResults()
    {
        return Graphs.Count > 0 && PointCount == 2;
    }

    /// <summary>Before the first end: another graph under the cursor, for the area between the two</summary>
    protected override IReadOnlyList<IFigure> FindFiguresInsteadOfPoint(Point unconstrainedCoordinates)
    {
        if (Graphs.Count != 1 || PointCount != (TempPoint != null ? 1 : 0))
        {
            return Array.Empty<IFigure>();
        }

        var first = Graphs[0];
        return Drawing.Figures
            .HitTestAll(unconstrainedCoordinates, figure => figure is FunctionGraph && figure != first && figure.Visible && figure.IsHitTestVisible)
            .ToList();
    }

    public override void MouseDown(object sender, MouseButtonEventArgs e)
    {
        // where the cursor is, as the hover preview asks: not where Shift snaps it to
        if (FindFigureInsteadOfPoint(Coordinates(e, false, false, false)) is FunctionGraph second)
        {
            RemoveTempPointIfNecessary();
            FoundDependencies.Add(second);
            CreateTempPoint(Coordinates(e));
            AdvertiseNextDependency();
            return;
        }

        base.MouseDown(sender, e);
    }

    /// <summary>A click on empty paper puts the end on the x-axis below it: only its X counts, and there it can be dragged along</summary>
    protected override IReadOnlyList<PointPlacement> FindPointPlacements(Point unconstrainedCoordinates, Point coordinates)
    {
        var placements = base.FindPointPlacements(unconstrainedCoordinates, coordinates);
        if (Drawing == null || Graphs.Count == 0)
        {
            return placements;
        }

        var axis = Drawing.GetAxisLine(AxisDirection.X);
        return placements
            .Select(placement => placement.Kind == PointPlacementKind.Free ? PointPlacement.OnFigure(axis, placement.Coordinates) : placement)
            .ToList();
    }

    protected override IEnumerable<IFigure> CreateFigures()
    {
        var graphs = Graphs;
        var points = FoundDependencies.OfType<IPoint>().ToList();
        yield return GraphArea.Create(
            Drawing,
            graphs[0],
            graphs.Count > 1 ? graphs[1] : null,
            Scanner.NameInExpression(points[0].Name),
            Scanner.NameInExpression(points[1].Name));
    }

    /// <summary>The area's page: its area and integral are right there, and the ends can be typed</summary>
    protected override void ShowCreatedFigure(IList<IFigure> figures)
    {
        var area = figures.OfType<GraphArea>().FirstOrDefault();
        if (area != null)
        {
            Drawing.RaiseDisplayProperties(area);
        }
    }

    protected override bool CanPlacePointOn(IFigure figure)
    {
        return base.CanPlacePointOn(figure) && !(figure is GraphArea);
    }

    public override string ConstructionHintText(Drawing.ConstructionStepCompleteEventArgs args)
    {
        var graphs = Graphs;
        if (graphs.Count == 0)
        {
            return HintText;
        }

        if (PointCount <= 1 && graphs.Count == 1)
        {
            return "Click where the area starts, or a second graph for the area between the two.";
        }

        if (PointCount <= 1)
        {
            return "Click where the area starts.";
        }

        return "Click where the area ends.";
    }

    public override string Name => "Area under graph";

    public override string HintText => "Click a graph, then where the area under it starts and where it ends.";

    /// <summary>A hump of a graph over the axis, filled down to the axis between two vertical edges</summary>
    public override FrameworkElement CreateIcon()
    {
        var builder = IconBuilder.BuildIcon();
        static double Curve(double x) => 0.52 - 0.26 * System.Math.Sin(System.Math.PI * (x - 0.06) / 0.88);
        const double axis = 0.8;
        const double start = 0.06;
        const double end = 0.94;

        var curve = new List<Point>();
        for (int i = 0; i <= 20; i++)
        {
            double x = start + (end - start) * i / 20;
            curve.Add(new Point(x, Curve(x)));
        }

        var area = new List<Point>(curve) { new Point(end, axis), new Point(start, axis) };
        builder.AddPolygon(area).BindTheme(Shape.FillProperty, nameof(AppTheme.ShapeIconFill));
        builder
            .Line(nameof(AppTheme.Guide), start, axis, start, Curve(start))
            .Line(nameof(AppTheme.Guide), end, axis, end, Curve(end))
            .Line(start, axis, end, axis)
            .Polyline(IconBuilder.AccentThickness, nameof(AppTheme.LineAccent), curve);
        return builder.Canvas;
    }
}
