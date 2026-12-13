// Port of Main/Avalonia/LiveGeometry/Figures/FigureLooks.cs: what a figure of a kind has to
// show besides a line - an inside that a fill style fills, and whether it has an outline of
// its own. Asked of a figure or of a class's prototype (the interfaces are getters that
// answer true, on either), since a file from before is brought up to date before any
// figure of it is made (LegacyShapeStyles).

const FigureLooks = {
    /** Whether a figure of the kind has an inside that can be filled, with a Fill and a Filled of its own (a Bezier path has its own) */
    canBeFilled(figure) {
        return figure.isShapeWithInterior === true && figure.isBezierPath !== true
            || figure.isAngleArc === true
            || figure.isBezier === true;
    },

    /** Whether the figure's own style is its fill and its outline is its side segments: a polygon */
    styleIsFill(figure) {
        return figure instanceof PolygonBase;
    },

    /** Whether a new figure of the kind shows its fill: a polygon, a sector, a circular segment, a region, the area under a graph */
    filledByDefault(figure) {
        return figure instanceof PolygonBase
            || figure.isRegionFigure === true
            || figure.isGraphArea === true
            || figure.isArc === true && figure.isShapeWithInterior === true;
    },

    /** Whether a new figure of the kind draws its outline: all but a region, the inside alone */
    outlinedByDefault(figure) {
        return figure.isRegionFigure !== true;
    }
};
