using System;

namespace LiveGeometry;

/// <summary>
/// What a figure of a kind has to show besides a line (2026-12-13): an inside that a fill
/// style fills, and whether it has an outline of its own. Asked by type, since a file from
/// before is brought up to date before any figure of it is made
/// (<see cref="LegacyShapeStyles"/>).
/// </summary>
public static class FigureLooks
{
    /// <summary>Whether a figure of the type has an inside that can be filled, with a Fill and a Filled of its own</summary>
    public static bool CanBeFilled(Type figureType)
    {
        return typeof(IShapeWithInterior).IsAssignableFrom(figureType)
            || typeof(AngleArc).IsAssignableFrom(figureType)
            || typeof(Bezier).IsAssignableFrom(figureType);
    }

    /// <summary>
    /// Whether the figure's own style is its fill: a polygon, whose outline is the segments
    /// along its sides, and a Bezier path, whose outline is its pieces. Every other figure
    /// with an inside draws its outline itself, in its line style.
    /// </summary>
    public static bool StyleIsFill(Type figureType)
    {
        return typeof(PolygonBase).IsAssignableFrom(figureType) || typeof(BezierPath).IsAssignableFrom(figureType);
    }

    /// <summary>
    /// Whether a new figure of the type shows its fill: a polygon, a sector, a circular
    /// segment, a region and the area under a graph do; a circle, an ellipse, an angle's
    /// mark and a curve are outlines until Filled is ticked
    /// </summary>
    public static bool FilledByDefault(Type figureType)
    {
        return typeof(PolygonBase).IsAssignableFrom(figureType)
            || typeof(Region).IsAssignableFrom(figureType)
            || typeof(GraphArea).IsAssignableFrom(figureType)
            || typeof(EllipseArcBase).IsAssignableFrom(figureType) && typeof(IShapeWithInterior).IsAssignableFrom(figureType);
    }

    /// <summary>Whether a new figure of the type draws its outline: all but a region, the inside alone</summary>
    public static bool OutlinedByDefault(Type figureType)
    {
        return !typeof(Region).IsAssignableFrom(figureType);
    }
}
