// Port of Main/Avalonia/LiveGeometry/Styles/FillStyle.cs: what the inside of a figure is
// filled with, and nothing of its outline, which is a line style (the figure's own for a
// circle or a sector, its side segments' for a polygon).

class FillStyle extends FigureStyle {
    static typeName = "FillStyle";

    constructor() {
        super();
        this.fill = new SolidColorBrush(Color.fromArgb(100, 255, 255, 200));
        this.texture = FillTexture.None;
    }

    static get properties() {
        return [["name", "string"], ["fill", "brush"], ["texture", "enum"]];
    }

    /** [StyleFor(PolygonBase)], BezierPathInterior: the figures whose own style is their fill */
    static supportsFigure(figure) {
        return figure instanceof PolygonBase || figure.isBezierPathInterior === true;
    }

    /** The brush a shape is filled with: the fill itself, or its color laid down with the texture when the style has one */
    get fillBrush() {
        if ((this.texture === FillTexture.Crayon || this.texture === FillTexture.FeltTip) && this.fill != null) {
            return new TexturedBrush(TexturedBrush.colorOf(this.fill), this.texture);
        }

        return this.fill;
    }
}
