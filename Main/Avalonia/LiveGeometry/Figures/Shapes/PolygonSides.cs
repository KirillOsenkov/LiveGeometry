using System.Collections.Generic;
using System.Linq;

namespace LiveGeometry;

/// <summary>
/// A polygon's outline is the segments along its sides (2026-12-13): figures of the drawing
/// like any, which every tool that makes a polygon draws with it, and which a click on a
/// side takes. The polygon itself draws no stroke. Its page styles them all at once
/// (<see cref="Polygon.SideStyles"/>), and they go to the front and to the back with it.
/// </summary>
public static class PolygonSides
{
    /// <summary>The visible segments along the sides of the polygon, each once; none for a figure that is no polygon on points of the drawing</summary>
    public static List<Segment> Of(IFigure polygon)
    {
        var result = new List<Segment>();
        var drawing = polygon.Drawing;
        if (drawing == null || !(polygon is Polygon) || polygon is Arrow)
        {
            return result;
        }

        var vertices = polygon.Dependencies;
        int count = vertices.Count;
        if (count < 2 || !vertices.All(vertex => vertex is IPoint))
        {
            return result;
        }

        for (int i = 0; i < count; i++)
        {
            var side = Transformer.FindSideSegment(drawing, vertices[i], vertices[(i + 1) % count]);
            if (side != null && !result.Contains(side))
            {
                result.Add(side);
            }
        }

        return result;
    }

    /// <summary>The style all the sides have; null while they differ or the polygon has none</summary>
    public static IFigureStyle CommonStyle(IFigure polygon)
    {
        var sides = Of(polygon);
        if (sides.Count == 0)
        {
            return null;
        }

        var style = sides[0].Style;
        return sides.All(side => side.Style == style) ? style : null;
    }

    /// <summary>
    /// A segment in the line style along each side of the polygon that has none, added to
    /// the drawing after the polygon: what a polygon drawn with a stroke of its own (in a
    /// file of another format) comes to. Hidden with a hidden polygon.
    /// </summary>
    public static List<Segment> AddMissing(Drawing drawing, Polygon polygon, IFigureStyle line)
    {
        var added = new List<Segment>();
        var vertices = polygon.Dependencies;
        int count = vertices.Count;
        if (count < 2 || !vertices.All(vertex => vertex is IPoint))
        {
            return added;
        }

        for (int i = 0; i < (count == 2 ? 1 : count); i++)
        {
            var from = (IPoint)vertices[i];
            var to = (IPoint)vertices[(i + 1) % count];
            if (from == to || Transformer.FindSideSegment(drawing, from, to) != null)
            {
                continue;
            }

            var side = Factory.CreateSegment(drawing, from, to);
            side.Style = line;
            side.Visible = polygon.Visible;
            side.Z = polygon.Z;
            Actions.Add(drawing, side);
            added.Add(side);
        }

        return added;
    }
}
