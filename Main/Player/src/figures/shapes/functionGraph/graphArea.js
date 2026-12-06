// Port of Main/Avalonia/LiveGeometry/Figures/Shapes/FunctionGraph/GraphArea.cs: the area
// between a function graph and the x-axis, or between two graphs, over an interval of x,
// filled, with the parts under the axis (under the second graph) in a style of their own
// when the file gives one. A figure with an inside, which a region takes as an operand.
// GraphAreaSampler works it out sample for sample as the app does. Left out: renames,
// the selection halo.

class GraphArea extends ShapeBase {
    static GridSteps = 256;
    static SimpsonSteps = 512;
    static Flatness = 1e-4;
    static MaxDepth = 8;
    static ClampFactor = 1e4;

    constructor() {
        super();
        this.from = new IntervalBound(this);
        this.to = new IntervalBound(this);
        this.lowerIsGraph = false;
        this.belowStyle = null;
        this.resolvedBelowStyle = null;
        this.parts = [];
        this.areaValue = NaN;
        this.integralValue = NaN;
    }

    get isGraphArea() {
        return true;
    }

    get isShapeWithInterior() {
        return true;
    }

    get isRegion() {
        return true;
    }

    defaultLayer() {
        return ZOrder.Polygons;
    }

    /** The graph the area is under */
    get upper() {
        return this.dependencies.length > 0 && this.dependencies[0].isFunctionGraph === true ? this.dependencies[0] : null;
    }

    /** The second graph; null for the area down to the x-axis */
    get lower() {
        return this.lowerIsGraph && this.dependencies.length > 1 && this.dependencies[1].isFunctionGraph === true ? this.dependencies[1] : null;
    }

    readXml(element) {
        super.readXml(element);
        this.from.setText(element.getAttribute("From"));
        this.to.setText(element.getAttribute("To"));
        this.lowerIsGraph = Xml.readBool(element, "Between", false);
        const below = Xml.element(element, "Below");
        const styleName = below?.getAttribute("Style");
        if (styleName != null && this.drawing?.styleManager != null) {
            this.belowStyle = this.drawing.styleManager.get(styleName) ?? null;
        }
    }

    /** The ends compiled again; the dependencies follow once both have */
    compile() {
        const fromCompiled = this.from.compile();
        const toCompiled = this.to.compile();
        if (!fromCompiled || !toCompiled || this.upper == null || this.drawing == null) {
            return;
        }

        const dependencies = [this.upper];
        if (this.lower != null) {
            dependencies.push(this.lower);
        }

        for (const dependency of [...this.from.dependencies, ...this.to.dependencies]) {
            if (!dependencies.includes(dependency)) {
                dependencies.push(dependency);
            }
        }

        if (dependencies.length === this.dependencies.length && dependencies.every((dependency, i) => dependency === this.dependencies[i])) {
            return;
        }

        const inDrawing = this.drawing.figures.contains(this);
        if (inDrawing) {
            this.unregisterFromDependencies();
        }

        this.dependencies = dependencies;
        if (inDrawing) {
            this.registerWithDependencies();
            this.recalculateAllDependents();
        }
    }

    ensureCompiled() {
        if (!this.from.isCompiled || !this.to.isCompiled) {
            this.compile();
        }
    }

    rebindExpressions() {
        this.compile();
    }

    /** Not while an end has no value, nor while a graph is missing */
    updateExistence() {
        this.ensureCompiled();
        super.updateExistence();
        if (this.exists && (this.upper == null
            || this.lowerIsGraph && this.lower == null
            || !isValidValue(this.from.value)
            || !isValidValue(this.to.value))) {
            this.exists = false;
        }
    }

    recalculate() {
        this.parts = [];
        this.areaValue = NaN;
        this.integralValue = NaN;
        if (!this.exists || this.upper == null) {
            return;
        }

        const start = this.from.value;
        const end = this.to.value;
        if (!isValidValue(start) || !isValidValue(end)) {
            return;
        }

        const sampler = new GraphAreaSampler(this.upper, this.lower);
        sampler.trace(Math.min(start, end), Math.max(start, end));
        this.parts = sampler.parts;
        this.areaValue = sampler.area;
        this.integralValue = end >= start ? sampler.integral : -sampler.integral;
    }

    /** The area between the graph and the axis (or the second graph): never negative */
    get area() {
        return this.exists ? this.areaValue : NaN;
    }

    /** The integral of f - g from the start to the end */
    get integral() {
        return this.exists ? this.integralValue : NaN;
    }

    get hasInside() {
        return this.exists && this.parts.length > 0 && this.area > 0;
    }

    containsPoint(point) {
        return this.exists && this.parts.some(part => GeometryMath.isPointInPolygon(part.outline, point));
    }

    nearestPointInside(point) {
        if (!this.hasInside) {
            return Point.infinite;
        }

        return this.containsPoint(point) ? point : this.nearestPointOfEdge(point);
    }

    nearestPointOfEdge(point) {
        let result = Point.infinite;
        let best = Infinity;
        for (const part of this.parts) {
            const candidate = GeometryMath.getNearestPointOnPolygonalChain(part.outline, point, true);
            const distance = candidate.distance(point);
            if (candidate.exists() && distance < best) {
                best = distance;
                result = candidate;
            }
        }

        return result;
    }

    /** The middle of the area by its weight; the middle of the graph while there is none */
    get center() {
        let sumArea = 0;
        let sumX = 0;
        let sumY = 0;
        for (const part of this.parts) {
            const outline = part.outline;
            for (let i = 0; i < outline.length; i++) {
                const a = outline[i];
                const b = outline[(i + 1) % outline.length];
                const cross = a.x * b.y - b.x * a.y;
                sumArea += cross;
                sumX += (a.x + b.x) * cross;
                sumY += (a.y + b.y) * cross;
            }
        }

        if (Math.abs(sumArea) > 0) {
            return new Point(sumX / (3 * sumArea), sumY / (3 * sumArea));
        }

        return this.upper?.center ?? new Point(0, 0);
    }

    /** The style below, as it looks under the theme on screen: the area's own unless the file gives another */
    applyStyle() {
        if (this.style != null) {
            const below = this.belowStyle ?? this.style;
            this.resolvedBelowStyle = below.resolve(AppTheme.of(this.drawing).name);
        }

        super.applyStyle();
    }

    get belowStroke() {
        const style = this.resolvedBelowStyle;
        if (style == null || style.color == null) {
            return null;
        }

        const width = style.strokeWidth ?? 1;
        return { color: style.color, width, dash: style.getDashArray ? style.getDashArray(width) : null };
    }

    get belowFill() {
        const style = this.resolvedBelowStyle;
        return style != null && style.fillBrush !== undefined ? style.fillBrush : null;
    }

    /** Inside, or on the edge */
    hitTest(point) {
        if (!this.visible || !this.exists || this.parts.length === 0) {
            return null;
        }

        if (this.containsPoint(point)) {
            return this;
        }

        const nearest = this.nearestPointOfEdge(point);
        return nearest.exists() && nearest.distance(point) <= this.cursorTolerance + this.toLogicalLength(this.strokeThickness) / 2 ? this : null;
    }

    render(renderer) {
        if (!this.isShown || this.parts.length === 0) {
            return;
        }

        for (const below of [false, true]) {
            const commands = [];
            const points = [];
            for (const part of this.parts.filter(part => part.isBelow === below)) {
                part.outline.forEach((corner, i) => {
                    const physical = this.drawing.coordinateSystem.toPhysical(corner);
                    commands.push({ op: i === 0 ? "move" : "line", x: physical.x, y: physical.y });
                    points.push(physical);
                });
                commands.push({ op: "close" });
            }

            if (points.length > 0) {
                renderer.drawPath(
                    commands,
                    below ? this.belowStroke : this.stroke,
                    below ? this.belowFill : this.fill,
                    CanvasRenderer.boxOf(points));
            }
        }
    }
}

/** One piece of an area under a graph: a polygon that doesn't cross itself, and whether it is under the axis (the second graph) */
class GraphAreaPart {
    constructor(outline, isBelow) {
        this.outline = outline;
        this.isBelow = isBelow;
    }
}

/** Port of GraphAreaSampler (GraphArea.cs): where both functions have values, cut where the graphs cross, a polygon and Simpson's integral for each piece */
class GraphAreaSampler {
    constructor(upper, lower) {
        this.upperGraph = upper;
        this.lowerGraph = lower;
        this.parts = [];
        this.area = NaN;
        this.integral = NaN;
        this.low = 0;
        this.high = 0;
        this.tolerance = 0;
        this.clamp = 0;
        this.diverges = false;
    }

    upperAt(x) {
        return this.upperGraph.getPointFromParameter(x).y;
    }

    lowerAt(x) {
        return this.lowerGraph == null ? 0 : this.lowerGraph.getPointFromParameter(x).y;
    }

    hasValues(x) {
        return isValidValue(this.upperAt(x)) && isValidValue(this.lowerAt(x));
    }

    trace(low, high) {
        this.low = low;
        this.high = high;
        this.area = 0;
        this.integral = 0;
        if (!(high > low)) {
            return;
        }

        const width = high - low;
        this.clamp = GraphArea.ClampFactor * Math.max(1, width);

        // how far the outline may stray: of the size of the area, its width and its height
        let height = 0;
        for (let i = 0; i <= GraphArea.GridSteps; i++) {
            const x = this.gridX(i);
            for (const y of [this.upperAt(x), this.lowerAt(x)]) {
                if (isValidValue(y)) {
                    height = Math.max(height, Math.min(this.clamp, Math.abs(y)));
                }
            }
        }

        this.tolerance = GraphArea.Flatness * (width + height);

        for (const stretch of this.stretches()) {
            if (stretch.startsAtGap && this.isPole(stretch.start) || stretch.endsAtGap && this.isPole(stretch.end)) {
                this.diverges = true;
            }

            this.addStretch(stretch.start, stretch.end);
        }

        if (this.diverges) {
            this.area = NaN;
            this.integral = NaN;
        }
    }

    gridX(i) {
        return i === GraphArea.GridSteps ? this.high : this.low + (this.high - this.low) * i / GraphArea.GridSteps;
    }

    isPole(x) {
        return !(Math.abs(this.upperAt(x)) <= this.clamp && Math.abs(this.lowerAt(x)) <= this.clamp);
    }

    jumps(x1, x2) {
        return this.upperGraph.isJump(x1, this.upperAt(x1), x2, this.upperAt(x2))
            || this.lowerGraph != null && this.lowerGraph.isJump(x1, this.lowerAt(x1), x2, this.lowerAt(x2));
    }

    /** The stretches where both functions have values and neither jumps: { start, end, startsAtGap, endsAtGap } */
    stretches() {
        const result = [];
        let start = NaN;
        let startsAtGap = false;
        let previous = this.low;
        let previousHas = false;
        for (let i = 0; i <= GraphArea.GridSteps; i++) {
            const x = this.gridX(i);
            const has = this.hasValues(x);
            if (i === 0) {
                if (has) {
                    start = x;
                }
            } else if (previousHas && !has) {
                result.push({ start, end: this.findEdge(previous, x), startsAtGap, endsAtGap: true });
                start = NaN;
            } else if (!previousHas && has) {
                start = this.findEdge(x, previous);
                startsAtGap = true;
            } else if (has && this.jumps(previous, x)) {
                const [before, after] = this.findJump(previous, x);
                result.push({ start, end: before, startsAtGap, endsAtGap: true });
                start = after;
                startsAtGap = true;
            }

            previous = x;
            previousHas = has;
        }

        if (previousHas) {
            result.push({ start, end: this.high, startsAtGap, endsAtGap: false });
        }

        return result;
    }

    findEdge(inside, outside) {
        for (let i = 0; i < 40; i++) {
            const middle = (inside + outside) / 2;
            if (this.hasValues(middle)) {
                inside = middle;
            } else {
                outside = middle;
            }
        }

        return inside;
    }

    findJump(x1, x2) {
        for (let i = 0; i < 40; i++) {
            const middle = (x1 + x2) / 2;
            if (!this.hasValues(middle)) {
                return [this.findEdge(x1, middle), this.findEdge(x2, middle)];
            }

            if (this.jumps(x1, middle)) {
                x2 = middle;
            } else {
                x1 = middle;
            }
        }

        return [x1, x2];
    }

    addStretch(start, end) {
        if (!(end > start)) {
            return;
        }

        const count = Math.max(8, Math.ceil(GraphArea.GridSteps * (end - start) / (this.high - this.low)));
        const cuts = [start];
        let previousX = start;
        let previousSign = this.signAt(start);
        for (let i = 1; i <= count; i++) {
            const x = i === count ? end : start + (end - start) * i / count;
            const sign = this.signAt(x);
            if (sign !== 0 && previousSign !== 0 && sign !== previousSign) {
                cuts.push(this.findCrossing(previousX, x, previousSign));
            }

            if (sign !== 0) {
                previousSign = sign;
                previousX = x;
            }
        }

        cuts.push(end);
        for (let i = 0; i + 1 < cuts.length; i++) {
            this.addPiece(cuts[i], cuts[i + 1]);
        }
    }

    /** 1 above, -1 under, 0 on it or where either has no value */
    signAt(x) {
        const difference = this.upperAt(x) - this.lowerAt(x);
        return difference > 0 ? 1 : difference < 0 ? -1 : 0;
    }

    findCrossing(x1, x2, sign1) {
        for (let i = 0; i < 60; i++) {
            const middle = (x1 + x2) / 2;
            if (this.signAt(middle) === sign1) {
                x1 = middle;
            } else {
                x2 = middle;
            }
        }

        return (x1 + x2) / 2;
    }

    addPiece(start, end) {
        if (!(end > start)) {
            return;
        }

        // the integral, by Simpson's rule over an even count of steps
        const steps = 2 * Math.max(4, Math.ceil(GraphArea.SimpsonSteps * (end - start) / (this.high - this.low) / 2));
        const h = (end - start) / steps;
        let sum = 0;
        for (let i = 0; i <= steps; i++) {
            const x = i === steps ? end : start + h * i;
            const weight = i === 0 || i === steps ? 1 : i % 2 === 1 ? 4 : 2;
            sum += weight * (this.upperAt(x) - this.lowerAt(x));
        }

        const piece = sum * h / 3;
        if (isValidValue(piece)) {
            this.integral += piece;
            this.area += Math.abs(piece);
        } else {
            this.diverges = true;
        }

        // the outline: along the upper graph, then back along the lower one
        let outline = [];
        this.sample(x => this.upperAt(x), start, end, outline);
        if (this.lowerGraph == null) {
            outline.push(new Point(end, 0));
            outline.push(new Point(start, 0));
        } else {
            const back = [];
            this.sample(x => this.lowerAt(x), start, end, back);
            back.reverse();
            outline.push(...back);
        }

        // the two meet at a crossing: one corner there, not two on top of each other
        outline = outline.filter((point, i) => i === 0 || !(point.x === outline[i - 1].x && point.y === outline[i - 1].y));
        if (outline.length > 1 && outline[outline.length - 1].x === outline[0].x && outline[outline.length - 1].y === outline[0].y) {
            outline.pop();
        }

        if (outline.length >= 3) {
            const middle = (start + end) / 2;
            this.parts.push(new GraphAreaPart(outline, this.upperAt(middle) < this.lowerAt(middle)));
        }
    }

    /** The curve from start to end: evenly, then halved where the middle is off the chord */
    sample(fn, start, end, result) {
        const count = Math.max(4, Math.ceil(64 * (end - start) / (this.high - this.low)));
        let previous = this.clamped(start, fn(start));
        if (previous.exists()) {
            result.push(previous);
        }

        for (let i = 1; i <= count; i++) {
            const x = i === count ? end : start + (end - start) * i / count;
            const next = this.clamped(x, fn(x));
            if (!next.exists()) {
                continue;
            }

            if (previous.exists()) {
                this.refine(fn, previous, next, GraphArea.MaxDepth, result);
            }

            result.push(next);
            previous = next;
        }
    }

    refine(fn, from, to, depth, result) {
        if (depth === 0) {
            return;
        }

        const x = (from.x + to.x) / 2;
        const middle = this.clamped(x, fn(x));
        if (!middle.exists() || Math.abs(middle.y - (from.y + to.y) / 2) <= this.tolerance) {
            return;
        }

        this.refine(fn, from, middle, depth - 1, result);
        result.push(middle);
        this.refine(fn, middle, to, depth - 1, result);
    }

    clamped(x, y) {
        return new Point(x, Math.max(-this.clamp, Math.min(this.clamp, y)));
    }
}

FigureTypes.register("GraphArea", GraphArea);
