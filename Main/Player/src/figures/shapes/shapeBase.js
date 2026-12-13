// Port of Main/Avalonia/LiveGeometry/Figures/Shapes/ShapeBase.cs: a figure drawn as one
// shape. In C# the shape is an Avalonia control the style is applied to; here the figure
// keeps the style resolved for the theme on screen (resolvedStyle) and draws itself in
// render. Left out: ghosts (a hidden figure shown while selected), selection halos, the
// pixel hit test of a shape (HitTestShape: what used it hit-tests its geometry instead).

class ShapeBase extends FigureBase {
    constructor() {
        super();
        this.layer = this.defaultLayer();
        this.resolvedStyle = null;
        this.resolvedFillStyle = null;
    }

    /** The layer a figure of this kind is drawn in (ZOrder) */
    defaultLayer() {
        return ZOrder.Figures;
    }

    /** Implementation of IMovable.MoveTo: MoveToCore (set coordinates) and UpdateVisual */
    moveTo(newPosition) {
        this.moveToCore(newPosition);
        this.updateVisual();
    }

    allowMove() {
        return !this.locked && this.dependencies.length === 0;
    }

    moveToCore(newLocation) {
    }

    updateVisual() {
    }

    /** Whether the shape is on the canvas and wants its geometry kept up to date */
    get isShown() {
        return this.exists && this.visible;
    }

    /** The style as it looks under the theme on screen: what the figure draws with */
    applyStyle() {
        if (this.style == null) {
            return;
        }

        const theme = AppTheme.of(this.drawing).name;
        this.resolvedStyle = this.style.resolve(theme);
        this.resolvedFillStyle = this.fillStyleValue != null ? this.fillStyleValue.resolve(theme) : null;
        if (this.drawing != null) {
            this.updateVisual();
        }
    }

    /** The width the shape is stroked with (Shape.StrokeThickness) */
    get strokeThickness() {
        return this.resolvedStyle?.strokeWidth ?? 1;
    }

    /** The stroke as a renderer takes it: color, width, dash; none for a figure that is not outlined */
    get stroke() {
        const style = this.resolvedStyle;
        if (style == null || style.color == null) {
            return null;
        }

        if (this.canBeFilled && !this.styleIsFill && !this.outlined) {
            return null;
        }

        const width = style.strokeWidth ?? 1;
        return { color: style.color, width, dash: style.getDashArray ? style.getDashArray(width) : null };
    }

    /**
     * The fill as a renderer takes it, or null for none: of a figure with an inside, its
     * fill style's while it is filled (a polygon's own style is its fill)
     */
    get fill() {
        const style = this.canBeFilled && !this.styleIsFill ? this.resolvedFillStyle : this.resolvedStyle;
        if (this.canBeFilled && !this.filled) {
            return null;
        }

        return style != null && style.fillBrush !== undefined ? style.fillBrush : null;
    }
}
