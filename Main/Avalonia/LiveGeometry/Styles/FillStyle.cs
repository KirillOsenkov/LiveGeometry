using Avalonia;
using Avalonia.Controls.Shapes;
using Avalonia.Media;

namespace LiveGeometry;

/// <summary>
/// What the inside of a figure is filled with, and nothing of its outline (2026-12-13):
/// the outline is a line style - the figure's own for a circle or a sector, its side
/// segments' for a polygon, its sides' for a Bezier path. Until then a shape style was
/// both (<see cref="ShapeStyle"/>, which a file from before is still read as).
/// </summary>
[StyleFor(typeof(PolygonBase))]
[StyleFor(typeof(BezierPath.BezierPathInterior))]
public class FillStyle : FigureStyle
{
    /// <summary>A triangle of the fill, outlined faintly in the theme's line so that a pale fill is seen in its cell</summary>
    public override FrameworkElement GetSampleGlyph()
    {
        var polygon = Factory.CreatePolygonShape();
        polygon.Points = new PointCollection()
        {
            new Point(0, 20),
            new Point(10, 0),
            new Point(20, 20)
        };
        polygon.Apply(this.GetWpfStyle());
        polygon.Stroke = new SolidColorBrush(AppTheme.Current.Line);
        polygon.StrokeThickness = 0.75;
        polygon.Tag = this;
        return polygon;
    }

    Brush mFill = new SolidColorBrush(Color.FromArgb(100, 255, 255, 200));
    [PropertyGridVisible]
    public Brush Fill
    {
        get => mFill;
        set
        {
            mFill = value;
            OnPropertyChanged("Fill");
        }
    }

    FillTexture mTexture = FillTexture.None;
    /// <summary>How the fill is laid down: poured (its brush as it is), or by hand in the fill's color, with a colored pencil or a felt-tip pen (<see cref="FillTextures"/>)</summary>
    [PropertyGridVisible]
    public FillTexture Texture
    {
        get => mTexture;
        set
        {
            mTexture = value;
            OnPropertyChanged("Texture");
        }
    }

    /// <summary>The fill as it is drawn on the figure's paper: the brush itself, or its texture</summary>
    public IBrush GetBrush(IFigure figure)
    {
        if (Texture == FillTexture.None || Fill == null)
        {
            return Fill;
        }

        // the pale spots show the paper the figure is on (a sample glyph: the theme's)
        var paper = figure?.Drawing?.Background;
        return FillTextures.Brush(Texture, FillTextures.ColorOf(Fill), paper != null ? FillTextures.ColorOf(paper) : AppTheme.Current.Paper);
    }

    protected override void ApplyToWpfStyle(Style existingStyle, IFigure figure)
    {
        base.ApplyToWpfStyle(existingStyle, figure);
        existingStyle.Setters.Add(new Setter(Shape.FillProperty, GetBrush(figure)));
        existingStyle.Setters.Add(new Setter(Shape.StrokeMiterLimitProperty, 1.0));
    }
}
