// Port of Main/Avalonia/LiveGeometry/Figures/Shapes/PolygonBase.cs

class PolygonBase extends ShapeBase {
    constructor() {
        super();
        this.vertices = null;
        this.vertexCoordinates = null;
    }

    get isPolygonalChain() {
        return true;
    }

    get isShapeWithInterior() {
        return true;
    }

    onDependenciesChanged() {
        this.updatePointCache();
    }

    updatePointCache() {
        this.vertices = this.dependencies.filter(f => f.isPoint === true);
        this.vertexCoordinates = this.vertices.map(() => new Point());
    }

    updateVisual() {
        if (this.vertices == null) {
            this.updatePointCache();
        }

        for (let i = 0; i < this.vertices.length; i++) {
            this.vertexCoordinates[i] = this.vertices[i].coordinates;
        }
    }

    render(renderer) {
        if (!this.isShown || this.vertexCoordinates == null) {
            return;
        }

        const points = this.vertexCoordinates.map(p => this.toPhysical(p));
        if (points.some(p => !p.exists())) {
            return;
        }

        // the inside alone: the outline is the segments along the sides
        renderer.drawPolygon(points, null, this.fill, true);
    }

    defaultLayer() {
        return ZOrder.Polygons;
    }

    /** Inside, filled or not: a polygon has no outline of its own to be hit on (its sides are segments, hit before it), so its inside is all there is of it */
    hitTest(point) {
        if (this.vertexCoordinates == null) {
            return null;
        }

        return GeometryMath.isPointInPolygon(this.vertexCoordinates, point) ? this : null;
    }

    get area() {
        return GeometryMath.area(this.vertexCoordinates);
    }

    // The inside as a region (IRegion)

    get isRegion() {
        return true;
    }

    get hasInside() {
        return this.vertices != null && this.vertices.length >= 3;
    }

    /** The vertices as they are right now (vertexCoordinates is the last visual's) */
    currentVertexCoordinates() {
        if (this.vertices == null) {
            this.updatePointCache();
        }

        return this.vertices.map(v => v.coordinates);
    }

    containsPoint(point) {
        return this.hasInside && GeometryMath.isPointInPolygon(this.currentVertexCoordinates(), point);
    }

    nearestPointInside(point) {
        if (!this.hasInside) {
            return Point.infinite;
        }

        const current = this.currentVertexCoordinates();
        return GeometryMath.isPointInPolygon(current, point) ? point : GeometryMath.getNearestPointOnPolygonalChain(current, point, true);
    }

    get isPerimeterProvider() {
        return true;
    }

    get perimeter() {
        return GeometryMath.distanceAround(this.vertexCoordinates);
    }

    get center() {
        return GeometryMath.midpoint(this.vertexCoordinates);
    }
}
