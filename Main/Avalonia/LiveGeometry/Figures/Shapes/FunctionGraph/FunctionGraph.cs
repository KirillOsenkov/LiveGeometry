using System;
using System.Collections.Generic;
using System.Linq;
using Avalonia;

namespace LiveGeometry;

public class FunctionGraph : Curve, ILinearFigure, IRenamableExpressions, IIntervalBoundPlaceholders
{
    public FunctionGraph()
    {
        from = new IntervalBound(this);
        to = new IntervalBound(this);
    }

    readonly IntervalBound from;
    readonly IntervalBound to;

    /// <summary>
    /// A sample every couple of pixels: at one per 10 px a sine of frequency 3 was a zigzag
    /// </summary>
    int StepCount
    {
        get
        {
            if (Drawing == null || Drawing.CoordinateSystem == null)
            {
                return 0;
            }
            return (int)Drawing.CoordinateSystem.PhysicalSize.X / 2;
        }
    }

    private Func<double, double> mFunction;
    public Func<double, double> Function
    {
        get => mFunction;
        private set
        {
            if (value != null)
            {
                mFunction = value;
                UpdateVisual();
            }
        }
    }

    protected override string Kind => "Function";

    /// <summary>Function f, g...</summary>
    protected override string FirstLetter => "f";

    /// <summary>"y = sin(x)", "y = sin(x) for 0 ≤ x ≤ A", "y = sqrt(x) for x ≥ 1"</summary>
    public override string Construction
    {
        get
        {
            if (string.IsNullOrEmpty(FunctionText))
            {
                return null;
            }

            var interval = DescribeInterval(from, to);
            return "y = " + FunctionText + (interval == null ? "" : " for " + interval);
        }
    }

    /// <summary>"0 ≤ x ≤ A", "x ≥ 1", "x ≤ 2"; null with no end. The ends as typed, in the order typed.</summary>
    public static string DescribeInterval(IntervalBound from, IntervalBound to)
    {
        if (from.IsOpen && to.IsOpen)
        {
            return null;
        }

        if (to.IsOpen)
        {
            return "x ≥ " + from.Text;
        }

        if (from.IsOpen)
        {
            return "x ≤ " + to.Text;
        }

        return from.Text + " ≤ x ≤ " + to.Text;
    }

    public override void ReadXml(System.Xml.Linq.XElement element)
    {
        base.ReadXml(element);
        mFunctionText = element.ReadString("Function");
        from.SetText(element.ReadString("From"));
        to.SetText(element.ReadString("To"));
    }

    public override void WriteXml(System.Xml.XmlWriter writer)
    {
        base.WriteXml(writer);
        writer.WriteAttributeString("Function", FunctionText);
        if (!from.IsOpen)
        {
            writer.WriteAttributeString("From", from.Text);
        }

        if (!to.IsOpen)
        {
            writer.WriteAttributeString("To", to.Text);
        }
    }

    /// <summary>
    /// Where the graph starts: an expression for x, or a point, whose X it is ("A");
    /// empty, the graph goes on past the window to the left. Either end may be the
    /// greater: the graph is drawn between them.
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

    /// <summary>Where the graph ends (see <see cref="From"/>); empty, it goes on past the window to the right</summary>
    [PropertyGridVisible]
    [PropertyGridName("To x = ")]
    [PropertyGridPreferredEditor("IntervalBound")]
    [PropertyGridDisallowMultiEdit]
    public string To
    {
        get => to.Text;
        set => SetBound(to, value);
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

    /// <summary>Whether the graph has an end on either side</summary>
    public bool IsBounded => !from.IsOpen || !to.IsOpen;

    /// <summary>The text of the end on the left (low) or on the right, From or To, whichever is there; null where the graph has none</summary>
    public string EndText(bool low)
    {
        // an empty From is the left, an empty To the right; two ends, the smaller is the left
        bool fromIsLow = from.IsOpen || to.IsOpen || from.Value <= to.Value;
        var bound = fromIsLow == low ? from : to;
        return bound.IsOpen ? null : bound.Text;
    }

    /// <summary>An empty From is no end on the left, an empty To none on the right</summary>
    public string PlaceholderOf(string propertyName)
    {
        return propertyName == nameof(From) ? "−∞" : propertyName == nameof(To) ? "∞" : null;
    }

    /// <summary>
    /// The x the graph is drawn over: between the two ends, the smaller first, an open
    /// side infinite (From on the left, To on the right); not a number at an end that has
    /// no value now
    /// </summary>
    public (double Low, double High) Interval
    {
        get
        {
            double start = from.IsOpen ? double.NegativeInfinity : from.Value;
            double end = to.IsOpen ? double.PositiveInfinity : to.Value;
            return start <= end ? (start, end) : (end, start);
        }
    }

    string mFunctionText;
    [PropertyGridVisible]
    [PropertyGridName("f(x) = ")]
    [PropertyGridPreferredEditor("Function")]
    [PropertyGridDisallowMultiEdit]
    public string FunctionText
    {
        get => mFunctionText;
        set
        {
            // the grid's editor only sets a function that compiles, and shows what is
            // wrong with one that doesn't (FunctionEditor)
            mFunctionText = value;
            Compile();
            RaiseConstructionChanged();
        }
    }

    /// <summary>The text follows renamed figures; the compiled function holds the figures already</summary>
    public void RenameInExpressions(ExpressionRenamer renamer)
    {
        var renamed = renamer.Rewrite(mFunctionText, isFunction: true);
        if (renamed != mFunctionText)
        {
            mFunctionText = renamed;
            RaisePropertyChanged(nameof(FunctionText));
        }

        from.Rename(renamer);
        to.Rename(renamer);
    }

    /// <summary>
    /// Compiles the text again. One that no longer compiles takes the graph out now, and
    /// what is on it, not at the next recalculation (not from inside <see cref="Compile"/>,
    /// which the graph's recalculation calls).
    /// </summary>
    public void RebindExpressions()
    {
        if (mFunctionText.IsEmpty())
        {
            return;
        }

        var result = Compile();
        if (!result.IsSuccess && Drawing != null && !Drawing.IsReading && Drawing.Figures.Contains(this))
        {
            this.RecalculateAllDependents();
        }
    }

    public IReadOnlyList<string> ExpressionTexts
    {
        get => new[] { mFunctionText, from.Text, to.Text };
        set
        {
            if (value[0] != mFunctionText)
            {
                mFunctionText = value[0];
                RaisePropertyChanged(nameof(FunctionText));
            }

            from.SetText(value[1]);
            to.SetText(value[2]);
        }
    }

    /// <summary>The function and the ends compiled again; what the function's compile said</summary>
    public CompileResult Compile()
    {
        var result = Compiler.Instance.CompileFunction(Drawing, FunctionText, figure => !figure.DependsOn(this));
        bool endsCompiled = from.Compile() & to.Compile();
        if (result.IsSuccess)
        {
            SetFunction(result, endsCompiled);
        }
        else if (mFunction != null)
        {
            // What it compiled to before goes too: it held the figures it named then (a
            // point on a figure let go, P.Parameter then failing), and the old graph was
            // drawn for the session, while the file read again had none
            mFunction = null;
            UpdateVisual();
        }

        return result;
    }

    /// <summary>The function, or an end, not compiled yet (a file being read compiles what it can, then the rest once all of it is in)</summary>
    void EnsureCompiled()
    {
        if (Function == null || !from.IsCompiled || !to.IsCompiled)
        {
            Compile();
        }
    }

    public override void Recalculate()
    {
        EnsureCompiled();
        base.Recalculate();
    }

    /// <summary>Not while an end has no value (a point it names doesn't exist)</summary>
    public override void UpdateExistence()
    {
        EnsureCompiled();
        base.UpdateExistence();
        if (Exists && (!from.IsOpen && !from.Value.IsValidValue() || !to.IsOpen && !to.Value.IsValidValue()))
        {
            Exists = false;
        }
    }

    /// <summary>
    /// The graph depends on what the function and the ends name. While an end doesn't
    /// compile yet (a file being read, the point it names not in yet) the dependencies
    /// stay as they are: the file has them all.
    /// </summary>
    void SetFunction(CompileResult result, bool endsCompiled)
    {
        Function = result.Function;
        if (!endsCompiled)
        {
            return;
        }

        // each once: the compile lists a figure as often as the text names it
        var dependencies = new List<IFigure>();
        foreach (var dependency in result.Dependencies.Concat(from.Dependencies).Concat(to.Dependencies))
        {
            if (!dependencies.Contains(dependency))
            {
                dependencies.Add(dependency);
            }
        }

        this.UnregisterFromDependencies();
        Dependencies.SetItems(dependencies);

        // See explanation in DrawingExpression.Recalculate().
        if (Drawing.Figures.Contains(this))
        {
            this.RegisterWithDependencies();
            this.RecalculateAllDependents();
        }
    }

    /// <summary>
    /// f(x), wherever the function has a value, the ends left aside (the area under the
    /// graph has ends of its own); not a number where there is no function, and where it
    /// throws (it was 0: a wrong value drawn as if it were one)
    /// </summary>
    public double CallFunction(double parameter)
    {
        if (Function == null)
        {
            return double.NaN;
        }

        try
        {
            return Function(parameter);
        }
        catch (Exception)
        {
            return double.NaN;
        }
    }

    public override void GetPoints(List<Point> result)
    {
        var stepCount = StepCount;
        if (stepCount == 0 || Function == null)
        {
            return;
        }

        CoordinateSystem coordinates = Drawing.CoordinateSystem;
        double minX = coordinates.MinimalVisibleX;
        double maxX = coordinates.MaximalVisibleX;

        // between the ends, where it has them: the samples as dense as across the window
        var (low, high) = Interval;
        if (IsBounded)
        {
            if (!(low <= high) || low > maxX || high < minX)
            {
                return;
            }

            double visibleWidth = maxX - minX;
            minX = System.Math.Max(minX, low);
            maxX = System.Math.Min(maxX, high);
            stepCount = System.Math.Max(2, (int)System.Math.Ceiling(stepCount * (maxX - minX) / visibleWidth));
        }

        // Far beyond the window one value is as good as another, and a coordinate of
        // 1e300 pixels is not drawn at all: exp(x^2) vanished whole. The piece that
        // leaves the window still leaves it steeply.
        double height = coordinates.MaximalVisibleY - coordinates.MinimalVisibleY;
        double lowest = coordinates.MinimalVisibleY - 10 * height;
        double highest = coordinates.MaximalVisibleY + 10 * height;

        Point Clamped(double x, double y)
        {
            return new Point(x, System.Math.Max(lowest, System.Math.Min(highest, y)));
        }

        double previousX = 0;
        double previousY = double.NaN;
        for (int i = 0; i <= stepCount; i++)
        {
            double x = i == stepCount ? maxX : minX + (maxX - minX) * i / stepCount;
            double y = CallFunction(x);
            if (!y.IsValidValue())
            {
                // the graph goes on to where the function stops having a value, not
                // only to the last sample before (sqrt(x) starts at 0, not in the air)
                if (i > 0 && previousY.IsValidValue())
                {
                    double edge = FindEdge(inside: previousX, outside: x);
                    result.Add(Clamped(edge, CallFunction(edge)));
                }

                AddGap(result);
            }
            else
            {
                if (i > 0 && !previousY.IsValidValue())
                {
                    double edge = FindEdge(inside: x, outside: previousX);
                    result.Add(Clamped(edge, CallFunction(edge)));
                }
                else if (previousY.IsValidValue()
                    && MayBeJump(previousY, y, coordinates)
                    && IsJump(previousX, previousY, x, y))
                {
                    AddGap(result);
                }

                result.Add(Clamped(x, y));
            }

            previousX = x;
            previousY = y;
        }
    }

    /// <summary>Between a place where the function has a value and one where it has none: the last place where it has</summary>
    public double FindEdge(double inside, double outside)
    {
        for (int i = 0; i < 20; i++)
        {
            double middle = (inside + outside) / 2;
            if (CallFunction(middle).IsValidValue())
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

    static void AddGap(List<Point> points)
    {
        if (points.Count > 0 && points[points.Count - 1].Exists())
        {
            points.Add(Gap);
        }
    }

    /// <summary>Units up for one across: a step of the graph steeper than this is looked into</summary>
    const double SteepSlope = 8;

    /// <summary>In pixels: a step of the graph that climbs less than this is no jump to look for</summary>
    const double JumpPixels = 24;

    /// <summary>
    /// Whether the line between two samples next to each other is worth looking into
    /// (<see cref="IsJump"/> costs a dozen more values of the function): it is long on
    /// the screen, and not wholly above or below the window, where it isn't seen
    /// </summary>
    static bool MayBeJump(double y1, double y2, CoordinateSystem coordinates)
    {
        if (System.Math.Abs(y2 - y1) * coordinates.UnitLength < JumpPixels)
        {
            return false;
        }

        bool bothAbove = y1 > coordinates.MaximalVisibleY && y2 > coordinates.MaximalVisibleY;
        bool bothBelow = y1 < coordinates.MinimalVisibleY && y2 < coordinates.MinimalVisibleY;
        return !bothAbove && !bothBelow;
    }

    /// <summary>
    /// Whether the function jumps between two samples next to each other, rather than
    /// climbs: 1/x across 0, tan x across its poles, floor(x) at every whole number.
    /// The two are then not joined - the line between them was drawn as if it were part
    /// of the graph, a vertical one at every pole. Told apart by halving the step
    /// towards the larger change: a climb gets smaller with the step, a jump stays.
    /// </summary>
    public bool IsJump(double x1, double y1, double x2, double y2)
    {
        double change = System.Math.Abs(y2 - y1);
        if (change <= SteepSlope * (x2 - x1))
        {
            return false;
        }

        for (int i = 0; i < 12; i++)
        {
            double middle = (x1 + x2) / 2;
            double y = CallFunction(middle);
            if (!y.IsValidValue())
            {
                return true;
            }

            if (System.Math.Abs(y - y1) > System.Math.Abs(y2 - y))
            {
                x2 = middle;
                y2 = y;
            }
            else
            {
                x1 = middle;
                y1 = y;
            }
        }

        return System.Math.Abs(y2 - y1) > change / 8;
    }

    /// <summary>x, kept between the ends: a point dragged along the graph stops at an end</summary>
    public override double GetNearestParameterFromPoint(Point point)
    {
        var (low, high) = Interval;
        return IsBounded && low <= high ? System.Math.Max(low, System.Math.Min(high, point.X)) : point.X;
    }

    /// <summary>Nowhere past an end: a point on the graph there doesn't exist, nor does a crossing</summary>
    public override Point GetPointFromParameter(double parameter)
    {
        if (IsBounded)
        {
            var (low, high) = Interval;
            if (!(parameter >= low && parameter <= high))
            {
                return new Point(parameter, double.NaN);
            }
        }

        return new Point(parameter, CallFunction(parameter));
    }

    /// <summary>The window across, but an end where the graph has one</summary>
    public override Tuple<double, double> GetParameterDomain()
    {
        CoordinateSystem coordinates = Drawing.CoordinateSystem;
        var (low, high) = Interval;
        double start = double.IsNegativeInfinity(low) ? coordinates.MinimalVisibleX : low;
        double end = double.IsPositiveInfinity(high) ? coordinates.MaximalVisibleX : high;
        return Tuple.Create(start, end);
    }

    /// <summary>Whether the graph goes on past the window on the left (no end there), and on the right</summary>
    public (bool Low, bool High) OpenEnds
    {
        get
        {
            var (low, high) = Interval;
            return (double.IsNegativeInfinity(low), double.IsPositiveInfinity(high));
        }
    }

    public override IFigure HitTest(Point point)
    {
        return base.HitTest(point);

        // The solution below fails to detect hits on high slope sections of functions. For example f(x) = x^3 or f(x) = 100 * x. - D.H.
        //return this.IsPointWithinTolerance(point) ? this : null;
    }
}
