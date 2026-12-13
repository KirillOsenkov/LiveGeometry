using System;
using System.Collections.Generic;
using System.Linq;
using Avalonia;
using Avalonia.Controls.Shapes;
using Avalonia.Media;

namespace LiveGeometry;

/// <summary>
/// One piece of an area under a graph: the polygon through the samples of the upper
/// graph and back along the lower one (or the x-axis), over a stretch where the two don't
/// cross, so that it never crosses itself
/// </summary>
public class GraphAreaPart
{
    public GraphAreaPart(List<Point> outline, bool isBelow)
    {
        Outline = outline;
        IsBelow = isBelow;
    }

    /// <summary>The corners in order, the last joined to the first</summary>
    public List<Point> Outline { get; }

    /// <summary>Whether the graph is under the axis (or under the second graph) here: the part is filled in the style below</summary>
    public bool IsBelow { get; }
}

/// <summary>
/// The area between a function graph and the x-axis, or between two graphs, over an
/// interval of x: a figure with an inside, filled, which the region tools take as they take
/// a polygon. Each end of the interval is an expression or a point (whose X it is,
/// <see cref="IntervalBound"/>), and either may be the greater; an empty end is the graph's
/// own, and infinite where the graph has none (<see cref="Ends"/>). Where the graph is under the
/// axis (under the second graph) the area is filled in a style of its own, the same as
/// above unless another is picked (<see cref="BelowStyle"/>). The area is the integral of
/// |f - g|, never negative and the same whichever end comes first; the integral is
/// signed, and from the end to the start it is the integral from the start to the end
/// taken negative. Where a function has no value the area has none either (a gap), and at a
/// pole, where the function grows past any bound, the area and the integral have no value.
/// </summary>
public class GraphArea : ShapeBase<Path>, IShapeWithInterior, IRegion, IRenamableExpressions, IIntervalBoundPlaceholders
{
    /// <summary>Samples of the interval looked at for where the functions have values, jump and cross</summary>
    public const int GridSteps = 256;

    /// <summary>Steps of Simpson's rule over the whole interval, shared among the pieces by their widths</summary>
    public const int SimpsonSteps = 512;

    /// <summary>How far a sample of the outline may be off the curve, of the size of the area</summary>
    public const double Flatness = 1e-4;

    /// <summary>How many times a step of the outline is halved at most where the curve bends</summary>
    public const int MaxDepth = 8;

    /// <summary>
    /// Of the width of the interval (at least 1): how far up or down the outline goes at
    /// most, and past what a value at a gap or a jump is a pole (1/x at 0, tan x at its poles)
    /// </summary>
    public const double ClampFactor = 1e4;

    // made before the base constructor runs, which applies the style
    readonly Path belowShape = new Path() { IsHitTestVisible = false };
    readonly IntervalBound from;
    readonly IntervalBound to;
    IFigureStyle belowStyle;
    IFigureStyle belowFillStyle;
    bool lowerIsGraph;
    List<GraphAreaPart> parts = new List<GraphAreaPart>();
    double area = double.NaN;
    double integral = double.NaN;
    SelectionHalo belowHalo;
    Avalonia.Controls.Canvas canvas;

    public GraphArea()
    {
        from = new IntervalBound(this);
        to = new IntervalBound(this);
        belowShape.Bind(Visual.IsVisibleProperty, Shape.GetObservable(Visual.IsVisibleProperty));
        belowShape.Bind(Visual.OpacityProperty, Shape.GetObservable(Visual.OpacityProperty));
    }

    /// <summary>The area under the graph, or between the two, between the ends as typed (a point's name, a number, an expression)</summary>
    public static GraphArea Create(Drawing drawing, FunctionGraph upper, FunctionGraph lower, string fromText, string toText)
    {
        var result = new GraphArea() { Drawing = drawing };
        result.lowerIsGraph = lower != null;
        result.Dependencies = lower == null ? new IFigure[] { upper } : new IFigure[] { upper, lower };
        result.from.SetText(fromText);
        result.to.SetText(toText);
        result.Compile();
        return result;
    }

    protected override string Kind => "Area";

    /// <summary>Area S, T...</summary>
    protected override string FirstLetter => "S";

    /// <summary>"under f from 0 to 2", "between f and g from A to B"</summary>
    public override string Construction
    {
        get
        {
            if (Upper == null)
            {
                return null;
            }

            string graphs = Lower == null
                ? "under " + ConstructionText.Of(Upper)
                : "between " + ConstructionText.Of(Upper) + " and " + ConstructionText.Of(Lower);
            return graphs
                + (from.IsOpen ? "" : " from " + from.Text)
                + (to.IsOpen ? "" : " to " + to.Text);
        }
    }

    protected override ZOrder DefaultLayer()
    {
        return ZOrder.Polygons;
    }

    protected override Path CreateShape()
    {
        return new Path() { StrokeJoin = PenLineJoin.Round };
    }

    /// <summary>The graph the area is under</summary>
    public FunctionGraph Upper => Dependencies.Count > 0 ? Dependencies[0] as FunctionGraph : null;

    /// <summary>The second graph, the area between the two; null for the area down to the x-axis</summary>
    public FunctionGraph Lower => lowerIsGraph && Dependencies.Count > 1 ? Dependencies[1] as FunctionGraph : null;

    /// <summary>The pieces of the area as last worked out, each a polygon that doesn't cross itself</summary>
    public IReadOnlyList<GraphAreaPart> Parts => parts;

    #region The ends

    /// <summary>
    /// Where the area starts: an expression for x, or a point, whose X it is ("A"); empty,
    /// where the graph starts (both graphs, for the area between two), and where the graph
    /// has no start, the area has none either: it is drawn to the edge of the window
    /// </summary>
    [PropertyGridVisible]
    [PropertyGridName("From x = ")]
    [PropertyGridPreferredEditor("IntervalBound")]
    [PropertyGridDisallowMultiEdit]
    public string From
    {
        get => from.Text;
        set => SetBound(from, value);
    }

    /// <summary>Where the area ends (see <see cref="From"/>; empty, where the graph ends); it may be left of the start, which turns the integral's sign</summary>
    [PropertyGridVisible]
    [PropertyGridName("To x = ")]
    [PropertyGridPreferredEditor("IntervalBound")]
    [PropertyGridDisallowMultiEdit]
    public string To
    {
        get => to.Text;
        set => SetBound(to, value);
    }

    /// <summary>An empty end is the graph's own: its end shows grayed in the box</summary>
    public string PlaceholderOf(string propertyName)
    {
        var graphs = new[] { Upper, Lower }.Where(graph => graph != null).ToList();
        return propertyName == nameof(From) ? EndPlaceholder(graphs, low: true)
            : propertyName == nameof(To) ? EndPlaceholder(graphs, low: false)
            : null;
    }

    /// <summary>
    /// What an empty From (low) or To of an area under these graphs stands for: the end of
    /// the graph that ends the area on that side (of two, the one whose end comes first going
    /// in), as typed for it; −∞ or ∞ where no graph has one
    /// </summary>
    public static string EndPlaceholder(IEnumerable<FunctionGraph> graphs, bool low)
    {
        FunctionGraph ending = null;
        double best = low ? double.NegativeInfinity : double.PositiveInfinity;
        foreach (var graph in graphs)
        {
            var (graphLow, graphHigh) = graph.Interval;
            double end = low ? graphLow : graphHigh;
            if (low ? end > best : end < best)
            {
                best = end;
                ending = graph;
            }
        }

        return ending?.EndText(low) ?? (low ? "−∞" : "∞");
    }

    void SetBound(IntervalBound bound, string text)
    {
        bound.SetText(text);
        Compile();
        if (Drawing != null && Drawing.Figures.Contains(this))
        {
            this.RecalculateAndUpdateVisual();
            this.RecalculateAllDependents();
        }

        RaiseConstructionChanged();
    }

    /// <summary>The ends compiled again; the dependencies follow once both have</summary>
    void Compile()
    {
        bool compiled = from.Compile() & to.Compile();
        if (!compiled || Upper == null || Drawing == null)
        {
            return;
        }

        // the graphs, then what the ends name
        var dependencies = new List<IFigure>() { Upper };
        if (Lower != null)
        {
            dependencies.Add(Lower);
        }

        foreach (var dependency in from.Dependencies.Concat(to.Dependencies))
        {
            if (!dependencies.Contains(dependency))
            {
                dependencies.Add(dependency);
            }
        }

        if (dependencies.SequenceEqual(Dependencies))
        {
            return;
        }

        bool inDrawing = Drawing.Figures.Contains(this);
        if (inDrawing)
        {
            this.UnregisterFromDependencies();
        }

        Dependencies.SetItems(dependencies);
        if (inDrawing)
        {
            this.RegisterWithDependencies();
            this.RecalculateAllDependents();
        }
    }

    void EnsureCompiled()
    {
        if (!from.IsCompiled || !to.IsCompiled)
        {
            Compile();
        }
    }

    public void RenameInExpressions(ExpressionRenamer renamer)
    {
        from.Rename(renamer);
        to.Rename(renamer);
    }

    public void RebindExpressions()
    {
        Compile();
    }

    public IReadOnlyList<string> ExpressionTexts
    {
        get => new[] { from.Text, to.Text };
        set
        {
            from.SetText(value[0]);
            to.SetText(value[1]);
        }
    }

    #endregion

    #region Working it out

    /// <summary>Not while an end typed has no value, nor while a graph is missing</summary>
    public override void UpdateExistence()
    {
        EnsureCompiled();
        base.UpdateExistence();
        if (Exists && (Upper == null
            || lowerIsGraph && Lower == null
            || !from.IsOpen && !from.Value.IsValidValue()
            || !to.IsOpen && !to.Value.IsValidValue()))
        {
            Exists = false;
        }
    }

    /// <summary>
    /// From and To as numbers. An empty end is the graphs' own on its side: From the left
    /// end of where both graphs are drawn, To the right end; infinite where a graph has no
    /// end there. Not a number for an end that has no value now.
    /// </summary>
    public (double Start, double End) Ends
    {
        get
        {
            var (low, high) = Upper.Interval;
            if (Lower != null)
            {
                var (lowerLow, lowerHigh) = Lower.Interval;
                low = System.Math.Max(low, lowerLow);
                high = System.Math.Min(high, lowerHigh);
            }

            return (from.IsOpen ? low : from.Value, to.IsOpen ? high : to.Value);
        }
    }

    /// <summary>
    /// The parts as drawn, and the area and the integral. An infinite end is drawn at the
    /// edge of the window (a pan or a zoom recalculates the drawing), and the values are then
    /// those of the whole area out to infinity (<see cref="ImproperValues"/>), whatever is in
    /// the window.
    /// </summary>
    public override void Recalculate()
    {
        parts = new List<GraphAreaPart>();
        area = double.NaN;
        integral = double.NaN;
        if (!Exists || Upper == null)
        {
            return;
        }

        var (start, end) = Ends;
        if (double.IsNaN(start) || double.IsNaN(end))
        {
            return;
        }

        double low = System.Math.Min(start, end);
        double high = System.Math.Max(start, end);
        var coordinates = Drawing.CoordinateSystem;
        var sampler = new GraphAreaSampler(Upper, Lower);
        sampler.Trace(
            double.IsNegativeInfinity(low) ? coordinates.MinimalVisibleX : low,
            double.IsPositiveInfinity(high) ? coordinates.MaximalVisibleX : high);
        parts = sampler.Parts;
        if (double.IsInfinity(low) || double.IsInfinity(high))
        {
            // an infinite end is -∞ on the left or +∞ on the right: from left to right
            (area, integral) = ImproperValues(low, high);
            return;
        }

        area = sampler.Area;
        integral = end >= start ? sampler.Integral : -sampler.Integral;
    }

    /// <summary>
    /// Of the area with an infinite end, out to infinity: stretches taken one after another
    /// from the last finite end (from 0 when both are infinite), the first 1 wide, then out
    /// to 10, 100... a million away (<see cref="TailDecades"/>), and their values added up
    /// (<see cref="SumOfTail"/>). The area and the integral of e^(-x) from 0 come out 1, of
    /// 1/x² from 1 they come out 1, of 1/x and x² infinite, and the integral of sin x has
    /// no value (its area is infinite).
    /// </summary>
    (double Area, double Integral) ImproperValues(double low, double high)
    {
        bool leftOpen = double.IsNegativeInfinity(low);
        bool rightOpen = double.IsPositiveInfinity(high);
        double areaSum = 0;
        double integralSum = 0;
        if (leftOpen)
        {
            var (tailArea, tailIntegral) = Tail(rightOpen ? 0 : high, direction: -1);
            areaSum += tailArea;
            integralSum += tailIntegral;
        }

        if (rightOpen)
        {
            var (tailArea, tailIntegral) = Tail(leftOpen ? 0 : low, direction: 1);
            areaSum += tailArea;
            integralSum += tailIntegral;
        }

        return (areaSum, integralSum);
    }

    /// <summary>How many times ten the last stretch of a tail ends away from where the tail starts: a million</summary>
    public const int TailDecades = 6;

    /// <summary>The area and the integral (left to right) from the anchor out to infinity on one side, direction -1 or 1</summary>
    (double Area, double Integral) Tail(double anchor, int direction)
    {
        var areas = new List<double>();
        var integrals = new List<double>();
        bool integralFollowed = true;
        double near = 0;
        for (int decade = 0; decade <= TailDecades; decade++)
        {
            double far = System.Math.Pow(10, decade);
            double a = anchor + direction * near;
            double b = anchor + direction * far;
            var sampler = new GraphAreaSampler(Upper, Lower);
            sampler.Trace(System.Math.Min(a, b), System.Math.Max(a, b), withOutlines: false);
            areas.Add(sampler.Area);

            // a stretch whose steps don't follow the function (one that swings faster than
            // they come) ends the integral's terms with no value: the area's go on, as what
            // they say of how it grows holds
            if (integralFollowed)
            {
                integralFollowed = System.Math.Abs(sampler.Integral - sampler.IntegralCheck) <= 1e-3 * sampler.Area + 1e-12;
                integrals.Add(integralFollowed ? sampler.Integral : double.NaN);
            }

            if (double.IsNaN(sampler.Area))
            {
                break;
            }

            near = far;
        }

        return (SumOfTail(areas), SumOfTail(integrals));
    }

    /// <summary>
    /// What stretches of a tail, each ten times as far out as the one before, add up to.
    /// When the last ones shrink (each less than 0.9 of the one before), the sum converges:
    /// with one sign they shrink like a geometric series (1/x² by tenths), and the rest of it
    /// is added; changing signs, the sum is taken as it is. When they don't shrink, it is
    /// infinite with their sign (1/x, x²), or has no value when the sign changes. A stretch
    /// with no value (a pole, past what a number holds, as e^x is, or one whose steps don't
    /// follow the function, as with sin x far out) ends the tail: infinite when the stretches
    /// before it grew with one sign.
    /// </summary>
    public static double SumOfTail(IReadOnlyList<double> terms)
    {
        int count = terms.Count;
        if (count == 0)
        {
            return double.NaN;
        }

        if (double.IsNaN(terms[count - 1]))
        {
            if (count >= 3 && terms[count - 2] != 0 && terms[count - 3] != 0
                && System.Math.Sign(terms[count - 2]) == System.Math.Sign(terms[count - 3])
                && System.Math.Abs(terms[count - 2]) > System.Math.Abs(terms[count - 3]))
            {
                return terms[count - 2] > 0 ? double.PositiveInfinity : double.NegativeInfinity;
            }

            return double.NaN;
        }

        double sum = terms.Sum();
        double last = terms[count - 1];
        if (System.Math.Abs(last) <= 1e-12 * System.Math.Max(1, System.Math.Abs(sum)) || count < 3)
        {
            return sum;
        }

        double first = terms[count - 3];
        double middle = terms[count - 2];
        double ratio1 = System.Math.Abs(middle / first);
        double ratio2 = System.Math.Abs(last / middle);
        bool oneSign = first != 0 && middle != 0
            && System.Math.Sign(first) == System.Math.Sign(middle)
            && System.Math.Sign(middle) == System.Math.Sign(last);
        if (ratio1 < 0.9 && ratio2 < 0.9)
        {
            return oneSign ? sum + last * ratio2 / (1 - ratio2) : sum;
        }

        return !oneSign ? double.NaN : last > 0 ? double.PositiveInfinity : double.NegativeInfinity;
    }

    /// <summary>The area between the graph and the axis (or the second graph): never negative</summary>
    public double Area => Exists ? area : double.NaN;

    /// <summary>The integral of f - g from the start to the end: negative where the graph is under, and negative again from right to left</summary>
    public double Integral => Exists ? integral : double.NaN;

    #endregion

    #region The inside (IRegion)

    public bool HasInside => Exists && parts.Count > 0 && Area > 0;

    public bool ContainsPoint(Point point)
    {
        return Exists && parts.Any(part => part.Outline.IsPointInPolygon(point));
    }

    public Point NearestPointInside(Point point)
    {
        if (!HasInside)
        {
            return Math.InfinitePoint;
        }

        if (ContainsPoint(point))
        {
            return point;
        }

        return NearestPointOfEdge(point);
    }

    Point NearestPointOfEdge(Point point)
    {
        var result = Math.InfinitePoint;
        double best = double.PositiveInfinity;
        foreach (var part in parts)
        {
            var candidate = Math.GetNearestPointOnPolygonalChain(part.Outline, point, isClosed: true);
            double distance = candidate.Distance(point);
            if (candidate.Exists() && distance < best)
            {
                best = distance;
                result = candidate;
            }
        }

        return result;
    }

    /// <summary>The middle of the area by its weight (what a point inside keeps its place from); the middle of the graph while there is no area</summary>
    public override Point Center
    {
        get
        {
            double sumArea = 0;
            double sumX = 0;
            double sumY = 0;
            foreach (var part in parts)
            {
                var outline = part.Outline;
                for (int i = 0; i < outline.Count; i++)
                {
                    var a = outline[i];
                    var b = outline[(i + 1) % outline.Count];
                    double cross = a.X * b.Y - b.X * a.Y;
                    sumArea += cross;
                    sumX += (a.X + b.X) * cross;
                    sumY += (a.Y + b.Y) * cross;
                }
            }

            if (System.Math.Abs(sumArea) > 0)
            {
                return new Point(sumX / (3 * sumArea), sumY / (3 * sumArea));
            }

            return Upper?.Center ?? new Point();
        }
    }

    #endregion

    #region Drawing

    /// <summary>
    /// The line around the parts where the graph is under the axis (under the second graph):
    /// the area's own line until another is picked, and picking the area's own again
    /// makes it follow that one once more
    /// </summary>
    [PropertyGridVisible]
    [PropertyGridName("Outline below")]
    [PropertyGridSection(PropertyGridSection.Style, 70)]
    [PropertyGridCustomValueProvider(typeof(StylePropertyValueProvider))]
    public IFigureStyle BelowStyle
    {
        get => belowStyle ?? Style;
        set
        {
            var own = value == Style ? null : value;
            if (own == belowStyle)
            {
                return;
            }

            if (belowStyle != null)
            {
                belowStyle.PropertyChanged -= BelowStyle_PropertyChanged;
            }

            belowStyle = own;
            if (belowStyle != null)
            {
                belowStyle.PropertyChanged += BelowStyle_PropertyChanged;
            }

            ApplyStyle();
        }
    }

    /// <summary>Whether the parts below have a line of their own (else they take the area's)</summary>
    public bool HasOwnBelowStyle => belowStyle != null;

    /// <summary>The fill of the parts below: the area's own until another is picked, as their line is (<see cref="BelowStyle"/>)</summary>
    [PropertyGridVisible]
    [PropertyGridName("Fill below")]
    [PropertyGridSection(PropertyGridSection.Style, 80)]
    [PropertyGridCustomValueProvider(typeof(StylePropertyValueProvider))]
    public IFigureStyle BelowFillStyle
    {
        get => belowFillStyle ?? FillStyle;
        set
        {
            var own = value == FillStyle ? null : value;
            if (own == belowFillStyle)
            {
                return;
            }

            if (belowFillStyle != null)
            {
                belowFillStyle.PropertyChanged -= BelowStyle_PropertyChanged;
            }

            belowFillStyle = own;
            if (belowFillStyle != null)
            {
                belowFillStyle.PropertyChanged += BelowStyle_PropertyChanged;
            }

            ApplyStyle();
        }
    }

    /// <summary>Whether the parts below have a fill of their own (else they take the area's)</summary>
    public bool HasOwnBelowFillStyle => belowFillStyle != null;

    void BelowStyle_PropertyChanged(object sender, System.ComponentModel.PropertyChangedEventArgs e)
    {
        if (Drawing != null && Drawing.IsRefreshingTheme)
        {
            return;
        }

        ApplyStyle();
    }

    public override void ApplyStyle()
    {
        if (Style != null)
        {
            this.Apply(belowShape, BelowStyle, Filled ? BelowFillStyle : null, Outlined);
        }

        base.ApplyStyle();
    }

    protected override void OnZIndexChanged()
    {
        base.OnZIndexChanged();
        belowShape.ZIndex = ZIndex;
    }

    public override void OnAddingToCanvas(Avalonia.Controls.Canvas newContainer)
    {
        base.OnAddingToCanvas(newContainer);
        canvas = newContainer;
        newContainer.Children.Add(belowShape);
    }

    public override void OnRemovingFromCanvas(Avalonia.Controls.Canvas leavingContainer)
    {
        base.OnRemovingFromCanvas(leavingContainer);
        leavingContainer.Children.Remove(belowShape);
        canvas = null;
        UpdateBelowHalo();
    }

    public override bool Selected
    {
        get => base.Selected;
        set
        {
            base.Selected = value;
            UpdateBelowHalo();
        }
    }

    /// <summary>The parts below have a halo of their own while the area is selected</summary>
    void UpdateBelowHalo()
    {
        bool needed = Selected && IsShown && canvas != null && parts.Any(part => part.IsBelow);
        if (needed == (belowHalo != null))
        {
            return;
        }

        if (needed)
        {
            belowHalo = new SelectionHalo(belowShape, isPoint: false);
            belowHalo.AddTo(canvas);
        }
        else
        {
            belowHalo.Remove();
            belowHalo = null;
        }
    }

    public override void UpdateVisual()
    {
        UpdateBelowHalo();
        if (!IsShown || Drawing == null)
        {
            return;
        }

        var coordinates = Drawing.CoordinateSystem;
        var box = BoxOfParts(coordinates);
        Shape.Data = CreateGeometry(coordinates, below: false, box);
        belowShape.Data = CreateGeometry(coordinates, below: true, box);
    }

    /// <summary>On the canvas, the box of all the parts, above and below</summary>
    Rect BoxOfParts(CoordinateSystem coordinates)
    {
        var corners = parts.SelectMany(part => part.Outline).Select(coordinates.ToPhysical).ToList();
        if (corners.Count == 0)
        {
            return default;
        }

        return new Rect(
            new Point(corners.Min(corner => corner.X), corners.Min(corner => corner.Y)),
            new Point(corners.Max(corner => corner.X), corners.Max(corner => corner.Y)));
    }

    /// <summary>
    /// The parts above, or those below, and two empty figures at the corners of the box of the
    /// whole area: a gradient is laid over the bounds of the geometry, and they make those the
    /// box of the whole area for both shapes. Over the box of the parts alone, the gradient
    /// moved on a part that stayed the same when another was added or removed (sin x from -1
    /// to 5, the left end moved past 0). An empty figure is neither filled nor stroked.
    /// </summary>
    StreamGeometry CreateGeometry(CoordinateSystem coordinates, bool below, Rect box)
    {
        var geometry = new StreamGeometry();
        using (var context = geometry.Open())
        {
            bool any = false;
            foreach (var part in parts.Where(part => part.IsBelow == below))
            {
                any = true;
                context.BeginFigure(coordinates.ToPhysical(part.Outline[0]), isFilled: true);
                for (int i = 1; i < part.Outline.Count; i++)
                {
                    context.LineTo(coordinates.ToPhysical(part.Outline[i]));
                }

                context.EndFigure(isClosed: true);
            }

            if (any)
            {
                foreach (var corner in new[] { box.TopLeft, box.BottomRight })
                {
                    context.BeginFigure(corner, isFilled: false);
                    context.EndFigure(isClosed: false);
                }
            }
        }

        return geometry;
    }

    /// <summary>Inside, or on the edge</summary>
    public override IFigure HitTest(Point point)
    {
        if (!Visible || !Exists || parts.Count == 0)
        {
            return null;
        }

        if (ContainsPoint(point))
        {
            return this;
        }

        var nearest = NearestPointOfEdge(point);
        return nearest.Exists() && nearest.Distance(point) <= CursorTolerance + ToLogical(Shape.StrokeThickness) / 2 ? this : null;
    }

    #endregion

    #region The file

    const string BelowElement = "Below";

    public override void ReadXml(System.Xml.Linq.XElement element)
    {
        base.ReadXml(element);
        from.SetText(element.ReadString("From"));
        to.SetText(element.ReadString("To"));
        lowerIsGraph = element.ReadBool("Between", false);
        var styleName = (string)element.Element(BelowElement)?.Attribute("Style");
        if (styleName != null && Drawing?.StyleManager?[styleName] is LineStyle belowLine)
        {
            BelowStyle = belowLine;
        }

        var fillName = (string)element.Element(BelowElement)?.Attribute("Fill");
        if (fillName != null && Drawing?.StyleManager?[fillName] is FillStyle belowFill)
        {
            BelowFillStyle = belowFill;
        }
    }

    /// <summary>The second graph is the second dependency when Between says so; the styles below are a child, so that the file keeps them with the styles it uses</summary>
    public override void WriteXml(System.Xml.XmlWriter writer)
    {
        base.WriteXml(writer);
        if (!from.IsOpen)
        {
            writer.WriteAttributeString("From", from.Text);
        }

        if (!to.IsOpen)
        {
            writer.WriteAttributeString("To", to.Text);
        }

        if (lowerIsGraph)
        {
            writer.WriteAttributeBool("Between", true);
        }

        if (belowStyle != null || belowFillStyle != null)
        {
            writer.WriteStartElement(BelowElement);
            if (belowStyle != null)
            {
                writer.WriteAttributeString("Style", belowStyle.Name);
            }

            if (belowFillStyle != null)
            {
                writer.WriteAttributeString("Fill", belowFillStyle.Name);
            }

            writer.WriteEndElement();
        }
    }

    #endregion
}

/// <summary>
/// Works out the area under a graph (or between two) over an interval: where both
/// functions have values and neither jumps, the stretches are cut where the graphs cross,
/// and each piece gets a polygon through samples of the two curves (more where a curve
/// bends) and its integral by Simpson's rule. The player has the same steps, sample for
/// sample (graphArea.js).
/// </summary>
public class GraphAreaSampler
{
    readonly FunctionGraph upper;
    readonly FunctionGraph lower;
    double low;
    double high;
    double tolerance;
    double clamp;
    bool diverges;
    bool withOutlines;

    public GraphAreaSampler(FunctionGraph upper, FunctionGraph lower)
    {
        this.upper = upper;
        this.lower = lower;
    }

    public List<GraphAreaPart> Parts { get; } = new List<GraphAreaPart>();

    /// <summary>The integral of |f - g|; not a number at a pole</summary>
    public double Area { get; private set; } = double.NaN;

    /// <summary>The integral of f - g from left to right; not a number at a pole</summary>
    public double Integral { get; private set; } = double.NaN;

    /// <summary>
    /// Without outlines: the integral again, by a quarter more steps. Far from it, the steps
    /// don't follow the function (sin x a million away, sampled every 1758): the two then
    /// disagree, as the steps would with any other count.
    /// </summary>
    public double IntegralCheck { get; private set; }

    /// <summary>f where the graph has a value (its own ends kept: past them it has none)</summary>
    double Upper(double x) => upper.GetPointFromParameter(x).Y;

    /// <summary>g, or the x-axis</summary>
    double Lower(double x) => lower == null ? 0 : lower.GetPointFromParameter(x).Y;

    bool HasValues(double x) => Upper(x).IsValidValue() && Lower(x).IsValidValue();

    /// <summary>The parts, the area and the integral between low and high; without outlines, the values alone (the tail of an area with an infinite end)</summary>
    public void Trace(double low, double high, bool withOutlines = true)
    {
        this.low = low;
        this.high = high;
        this.withOutlines = withOutlines;
        Area = 0;
        Integral = 0;
        IntegralCheck = 0;
        if (!(high > low))
        {
            return;
        }

        double width = high - low;
        clamp = GraphArea.ClampFactor * System.Math.Max(1, width);

        // how far the outline may stray: of the size of the area, its width and its height
        double height = 0;
        for (int i = 0; withOutlines && i <= GraphArea.GridSteps; i++)
        {
            double x = GridX(i);
            foreach (double y in new[] { Upper(x), Lower(x) })
            {
                if (y.IsValidValue())
                {
                    height = System.Math.Max(height, System.Math.Min(clamp, System.Math.Abs(y)));
                }
            }
        }

        tolerance = GraphArea.Flatness * (width + height);

        foreach (var (start, end, startsAtGap, endsAtGap) in Stretches())
        {
            if (startsAtGap && IsPole(start) || endsAtGap && IsPole(end))
            {
                diverges = true;
            }

            AddStretch(start, end);
        }

        if (diverges)
        {
            Area = double.NaN;
            Integral = double.NaN;
        }
    }

    double GridX(int i)
    {
        return i == GraphArea.GridSteps ? high : low + (high - low) * i / GraphArea.GridSteps;
    }

    bool IsPole(double x)
    {
        return !(System.Math.Abs(Upper(x)) <= clamp && System.Math.Abs(Lower(x)) <= clamp);
    }

    bool Jumps(double x1, double x2)
    {
        return upper.IsJump(x1, Upper(x1), x2, Upper(x2))
            || lower != null && lower.IsJump(x1, Lower(x1), x2, Lower(x2));
    }

    /// <summary>The stretches of the interval where both functions have values and neither jumps, and whether each end is at a gap or a jump rather than an end of the interval</summary>
    List<(double Start, double End, bool StartsAtGap, bool EndsAtGap)> Stretches()
    {
        var result = new List<(double, double, bool, bool)>();
        double start = double.NaN;
        bool startsAtGap = false;
        double previous = low;
        bool previousHas = false;
        for (int i = 0; i <= GraphArea.GridSteps; i++)
        {
            double x = GridX(i);
            bool has = HasValues(x);
            if (i == 0)
            {
                if (has)
                {
                    start = x;
                }
            }
            else if (previousHas && !has)
            {
                result.Add((start, FindEdge(inside: previous, outside: x), startsAtGap, true));
                start = double.NaN;
            }
            else if (!previousHas && has)
            {
                start = FindEdge(inside: x, outside: previous);
                startsAtGap = true;
            }
            else if (has && Jumps(previous, x))
            {
                var (before, after) = FindJump(previous, x);
                result.Add((start, before, startsAtGap, true));
                start = after;
                startsAtGap = true;
            }

            previous = x;
            previousHas = has;
        }

        if (previousHas)
        {
            result.Add((start, high, startsAtGap, false));
        }

        return result;
    }

    /// <summary>Between a place where both functions have values and one where one has none: the last place where both have</summary>
    double FindEdge(double inside, double outside)
    {
        for (int i = 0; i < 40; i++)
        {
            double middle = (inside + outside) / 2;
            if (HasValues(middle))
            {
                inside = middle;
            }
            else
            {
                outside = middle;
            }
        }

        return inside;
    }

    /// <summary>A jump between two samples, closed in to the last place before it and the first after</summary>
    (double Before, double After) FindJump(double x1, double x2)
    {
        for (int i = 0; i < 40; i++)
        {
            double middle = (x1 + x2) / 2;
            if (!HasValues(middle))
            {
                return (FindEdge(inside: x1, outside: middle), FindEdge(inside: x2, outside: middle));
            }

            if (Jumps(x1, middle))
            {
                x2 = middle;
            }
            else
            {
                x1 = middle;
            }
        }

        return (x1, x2);
    }

    /// <summary>A stretch cut where the graphs cross, each piece filled and integrated on its own</summary>
    void AddStretch(double start, double end)
    {
        if (!(end > start))
        {
            return;
        }

        int count = System.Math.Max(8, (int)System.Math.Ceiling(GraphArea.GridSteps * (end - start) / (high - low)));
        var cuts = new List<double>() { start };
        double previousX = start;
        int previousSign = SignAt(start);
        for (int i = 1; i <= count; i++)
        {
            double x = i == count ? end : start + (end - start) * i / count;
            int sign = SignAt(x);
            if (sign != 0 && previousSign != 0 && sign != previousSign)
            {
                cuts.Add(FindCrossing(previousX, x, previousSign));
            }

            if (sign != 0)
            {
                previousSign = sign;
                previousX = x;
            }
        }

        cuts.Add(end);
        for (int i = 0; i + 1 < cuts.Count; i++)
        {
            AddPiece(cuts[i], cuts[i + 1]);
        }
    }

    /// <summary>The integral of f - g from start to end by Simpson's rule over an even count of steps</summary>
    double Simpson(double start, double end, int steps)
    {
        double h = (end - start) / steps;
        double sum = 0;
        for (int i = 0; i <= steps; i++)
        {
            double x = i == steps ? end : start + h * i;
            double weight = i == 0 || i == steps ? 1 : i % 2 == 1 ? 4 : 2;
            sum += weight * (Upper(x) - Lower(x));
        }

        return sum * h / 3;
    }

    /// <summary>Which side of the lower graph the upper one is: 1 above, -1 under, 0 on it or where either has no value (Math.Sign throws on NaN)</summary>
    int SignAt(double x)
    {
        double difference = Upper(x) - Lower(x);
        return difference > 0 ? 1 : difference < 0 ? -1 : 0;
    }

    /// <summary>Where f - g changes sign between the two, the first having the sign given</summary>
    double FindCrossing(double x1, double x2, int sign1)
    {
        for (int i = 0; i < 60; i++)
        {
            double middle = (x1 + x2) / 2;
            if (SignAt(middle) == sign1)
            {
                x1 = middle;
            }
            else
            {
                x2 = middle;
            }
        }

        return (x1 + x2) / 2;
    }

    void AddPiece(double start, double end)
    {
        if (!(end > start))
        {
            return;
        }

        // the integral, by Simpson's rule over an even count of steps
        int steps = 2 * System.Math.Max(4, (int)System.Math.Ceiling(GraphArea.SimpsonSteps * (end - start) / (high - low) / 2));
        double piece = Simpson(start, end, steps);
        if (piece.IsValidValue())
        {
            Integral += piece;
            Area += System.Math.Abs(piece);
        }
        else
        {
            diverges = true;
        }

        if (!withOutlines)
        {
            // the values alone, of a stretch of a tail: the integral once more, with a
            // quarter more steps, to tell whether the steps follow the function
            IntegralCheck += Simpson(start, end, 2 * (int)System.Math.Ceiling(steps * 5 / 8.0));
            return;
        }

        // the outline: along the upper graph, then back along the lower one
        var outline = new List<Point>();
        Sample(Upper, start, end, outline);
        if (lower == null)
        {
            outline.Add(new Point(end, 0));
            outline.Add(new Point(start, 0));
        }
        else
        {
            var back = new List<Point>();
            Sample(Lower, start, end, back);
            back.Reverse();
            outline.AddRange(back);
        }

        // the two meet at a crossing: one corner there, not two on top of each other
        outline = outline.Where((point, i) => i == 0 || point != outline[i - 1]).ToList();
        if (outline.Count > 1 && outline[outline.Count - 1] == outline[0])
        {
            outline.RemoveAt(outline.Count - 1);
        }

        if (outline.Count >= 3)
        {
            double middle = (start + end) / 2;
            Parts.Add(new GraphAreaPart(outline, isBelow: Upper(middle) < Lower(middle)));
        }
    }

    /// <summary>The curve from start to end: evenly, then halved where the middle is off the chord</summary>
    void Sample(Func<double, double> function, double start, double end, List<Point> result)
    {
        // (a sample with no value, in a gap too narrow for the grid to see, is left out)
        int count = System.Math.Max(4, (int)System.Math.Ceiling(64 * (end - start) / (high - low)));
        var previous = Clamped(start, function(start));
        if (previous.Exists())
        {
            result.Add(previous);
        }

        for (int i = 1; i <= count; i++)
        {
            double x = i == count ? end : start + (end - start) * i / count;
            var next = Clamped(x, function(x));
            if (!next.Exists())
            {
                continue;
            }

            if (previous.Exists())
            {
                Refine(function, previous, next, GraphArea.MaxDepth, result);
            }

            result.Add(next);
            previous = next;
        }
    }

    void Refine(Func<double, double> function, Point from, Point to, int depth, List<Point> result)
    {
        if (depth == 0)
        {
            return;
        }

        double x = (from.X + to.X) / 2;
        var middle = Clamped(x, function(x));
        if (!middle.Exists() || System.Math.Abs(middle.Y - (from.Y + to.Y) / 2) <= tolerance)
        {
            return;
        }

        Refine(function, from, middle, depth - 1, result);
        result.Add(middle);
        Refine(function, middle, to, depth - 1, result);
    }

    Point Clamped(double x, double y)
    {
        return new Point(x, System.Math.Max(-clamp, System.Math.Min(clamp, y)));
    }
}
