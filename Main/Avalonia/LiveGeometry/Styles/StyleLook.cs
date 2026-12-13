namespace LiveGeometry;

/// <summary>
/// The two styles of a shape's look: the line of its outline (null for none) and the fill
/// of its inside (null where it is not filled)
/// </summary>
public class StyleLook
{
    public IFigureStyle Line { get; set; }

    public IFigureStyle Fill { get; set; }
}

/// <summary>
/// A line and a fill that go together, offered in one click (<see cref="StyleManager.GetPairs"/>).
/// No style of its own: the figure gets the two, each edited by itself afterwards.
/// </summary>
public class StylePair
{
    public StylePair(LineStyle line, FillStyle fill)
    {
        Line = line;
        Fill = fill;
    }

    public LineStyle Line { get; }

    public FillStyle Fill { get; }

    public override bool Equals(object obj)
    {
        return obj is StylePair other && other.Line == Line && other.Fill == Fill;
    }

    public override int GetHashCode()
    {
        return System.HashCode.Combine(Line, Fill);
    }
}
