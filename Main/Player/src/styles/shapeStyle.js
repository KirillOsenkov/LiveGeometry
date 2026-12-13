// Port of Main/Avalonia/LiveGeometry/Styles/ShapeStyle.cs: a stroke and a fill in one. A
// point's style is one (PointStyle); no other figure has one, since the outline and the
// inside of a shape have a style each (LineStyle, FillStyle). A file from before, which
// says ShapeStyle, is brought up to date before it is read (LegacyShapeStyles).

class ShapeStyle extends LineStyle {
    static typeName = "ShapeStyle";

    constructor() {
        super();
        this.fill = new SolidColorBrush(Color.fromArgb(100, 255, 255, 200));
        this.isFilled = true;
        this.texture = FillTexture.None;
    }

    static get properties() {
        return [["name", "string"], ["fill", "brush"], ["isFilled", "bool"], ["texture", "enum"], ["color", "color"], ["strokeWidth", "double"], ["dash", "enum"]];
    }

    /** No figure takes one (a point takes a PointStyle) */
    static supportsFigure(figure) {
        return false;
    }

    /** The brush a shape is filled with right now: none while not filled, the fill's color laid down with the texture when the style has one */
    get fillBrush() {
        if (!this.isFilled) {
            return null;
        }

        if ((this.texture === FillTexture.Crayon || this.texture === FillTexture.FeltTip) && this.fill != null) {
            return new TexturedBrush(TexturedBrush.colorOf(this.fill), this.texture);
        }

        return this.fill;
    }
}
