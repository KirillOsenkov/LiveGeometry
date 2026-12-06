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
/// cursor. The ends may also be typed, or left out: from the first graph on, the side panel
/// has From and To, which show the graph's own ends grayed while they are empty (that is what
/// an empty end stands for), take the name of an end clicked, and Done (Enter and a right
/// click do the same) makes the area with what they hold.
/// </summary>
[Category(BehaviorCategories.Coordinates)]
[Order(2)]
public class GraphAreaCreator : FigureCreator
{
    GraphAreaPanel panel;

    IReadOnlyList<FunctionGraph> Graphs => FoundDependencies.OfType<FunctionGraph>().ToList();

    // the clicked ends, and the point following the cursor
    int PointCount => FoundDependencies.Count(found => found is IPoint);

    /// <summary>The ends clicked, without the point following the cursor</summary>
    IReadOnlyList<IPoint> ClickedEnds => FoundDependencies.OfType<IPoint>().Where(point => point != TempPoint).ToList();

    /// <summary>
    /// The tool's panel from the first graph on: the same one through the construction, so
    /// that what was typed stays, showing the names of the ends clicked so far
    /// </summary>
    public override object PropertyBag
    {
        get
        {
            if (Transaction == null || Graphs.Count == 0)
            {
                panel = null;
                return null;
            }

            panel ??= new GraphAreaPanel(this);
            panel.ShowClickedEnds(ClickedEnds.Select(point => Scanner.NameInExpression(point.Name)).ToList());
            return panel;
        }
    }

    [PropertyGridName("Area under graph")]
    public class GraphAreaPanel : ToolPanel, INotifyPropertyChanged, IIntervalBoundPlaceholders
    {
        readonly GraphAreaCreator tool;

        public GraphAreaPanel(GraphAreaCreator tool)
        {
            this.tool = tool;
        }

        public event PropertyChangedEventHandler PropertyChanged;

        /// <summary>Where the area starts, as on its page; empty, where the graph starts</summary>
        [PropertyGridVisible]
        [PropertyGridEvent("KeyDown", "Bound_KeyDown")]
        [PropertyGridName("From x = ")]
        [PropertyGridPreferredEditor("IntervalBound")]
        public string From { get; set; } = "";

        /// <summary>Where the area ends; empty, where the graph ends</summary>
        [PropertyGridVisible]
        [PropertyGridEvent("KeyDown", "Bound_KeyDown")]
        [PropertyGridName("To x = ")]
        [PropertyGridPreferredEditor("IntervalBound")]
        public string To { get; set; } = "";

        internal void Bound_KeyDown(object sender, Avalonia.Input.KeyEventArgs e)
        {
            if (e.Key == Avalonia.Input.Key.Enter)
            {
                Done();
                e.Handled = true;
            }
        }

        /// <summary>Makes the area with the ends in the boxes: the graph's own end for each left empty</summary>
        [PropertyGridVisible]
        [PropertyGridIcon(PropertyGridIcon.Check)]
        public void Done()
        {
            tool.TryFinish();
        }

        /// <summary>The ends of the graphs clicked so far, grayed in the empty boxes</summary>
        public string PlaceholderOf(string propertyName)
        {
            return propertyName == nameof(From) ? GraphArea.EndPlaceholder(tool.Graphs, low: true)
                : propertyName == nameof(To) ? GraphArea.EndPlaceholder(tool.Graphs, low: false)
                : null;
        }

        /// <summary>An end clicked goes into its box: the first into From, the second into To</summary>
        public void ShowClickedEnds(IReadOnlyList<string> names)
        {
            if (names.Count > 0 && From != names[0])
            {
                From = names[0];
                PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(nameof(From)));
            }

            if (names.Count > 1 && To != names[1])
            {
                To = names[1];
                PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(nameof(To)));
            }
        }

        /// <summary>Whether both ends compile or are empty, with what is wrong under a box that doesn't</summary>
        public bool Check()
        {
            return CheckBound(nameof(From), From) & CheckBound(nameof(To), To);
        }

        bool CheckBound(string propertyName, string text)
        {
            if (string.IsNullOrWhiteSpace(text))
            {
                ReportError(propertyName, null);
                return true;
            }

            var result = IntervalBound.Compile(tool.Drawing, text, isFigureAllowed: null);
            ReportError(propertyName, result.GetErrorText());
            return result.IsSuccess;
        }

        /// <summary>The panel's title: the tool's name</summary>
        public override string ToString()
        {
            return tool.Name;
        }
    }

    /// <summary>A new construction starts with empty boxes</summary>
    public override void Started()
    {
        base.Started();
        panel = null;
    }

    /// <summary>
    /// Makes the area with the graphs clicked and the ends in the panel (or clicked); false
    /// before a graph is clicked. An end that doesn't compile keeps the construction going,
    /// with what is wrong under its box.
    /// </summary>
    bool TryFinish()
    {
        if (Transaction == null || Graphs.Count == 0)
        {
            return false;
        }

        if (panel != null && !panel.Check())
        {
            return true;
        }

        RemoveTempPointIfNecessary();
        RemoveIntermediateFigureIfNecessary();
        AddFiguresAndRestart();
        return true;
    }

    public override void MouseRightClick(object sender, MouseButtonEventArgs e)
    {
        if (TryFinish())
        {
            return;
        }

        base.MouseRightClick(sender, e);
    }

    public override void KeyDown(object sender, Avalonia.Input.KeyEventArgs e)
    {
        if (e.Key == Avalonia.Input.Key.Enter && TryFinish())
        {
            e.Handled = true;
            return;
        }

        base.KeyDown(sender, e);
    }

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

    /// <summary>
    /// Before the first end, a click on another graph takes it, for the area between the two.
    /// Here, not in MouseDown: the base's MouseDown notes where the button went down first,
    /// and without it MouseUp measured from the click before, took the click for a drag and
    /// clicked again where the button came up, which made the first end on the second graph.
    /// </summary>
    protected override void Click(Point coordinates)
    {
        // where the cursor is, as the hover preview asks: not where Shift snaps it to
        if (FindFigureInsteadOfPoint(ClickedUnconstrainedCoordinates) is FunctionGraph second)
        {
            RemoveTempPointIfNecessary();
            FoundDependencies.Add(second);
            CreateTempPoint(coordinates);
            AdvertiseNextDependency();
            return;
        }

        base.Click(coordinates);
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
        // an end clicked (or the point following the cursor, for the preview), else what the
        // panel's box holds: empty is the graph's own end
        var graphs = Graphs;
        var points = FoundDependencies.OfType<IPoint>().ToList();
        yield return GraphArea.Create(
            Drawing,
            graphs[0],
            graphs.Count > 1 ? graphs[1] : null,
            points.Count > 0 ? Scanner.NameInExpression(points[0].Name) : panel?.From ?? "",
            points.Count > 1 ? Scanner.NameInExpression(points[1].Name) : panel?.To ?? "");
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
            return "Click where the area starts, or a second graph for the area between the two. Done (or Enter) makes the area as far as the graph goes.";
        }

        if (PointCount <= 1)
        {
            return "Click where the area starts. Done (or Enter) makes the area as far as the graphs go.";
        }

        return "Click where the area ends. Done (or Enter) leaves the end out: the area goes as far as the graph does.";
    }

    public override string Name => "Area under graph";

    public override string HintText => "Click a graph, then where the area under it starts and where it ends, or Done to leave an end out.";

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
