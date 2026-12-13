using Avalonia;
using Avalonia.Media;
using Avalonia.Controls.Shapes;

namespace LiveGeometry;

/// <summary>
/// A stroke and a fill in one. A point's style is one (<see cref="PointStyle"/>); no other
/// figure has one since 2026-12-13, when the outline and the inside of a shape got a style
/// each (a <see cref="LineStyle"/> and a <see cref="FillStyle"/>). It is still what a
/// file from before says a shape looks like, and what a reader of another format
/// describes a look with: <see cref="StyleManager.LookOf"/> makes the two styles of it.
/// </summary>
public class ShapeStyle : LineStyle
{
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
        Resolve().OnApplied(null, polygon);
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

    bool mIsFilled = true;
    [PropertyGridVisible]
    [PropertyGridName("Filled")]
    public bool IsFilled
    {
        get => mIsFilled;
        set
        {
            mIsFilled = value;
            OnPropertyChanged("IsFilled");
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

    protected override void ApplyToWpfStyle(Style existingStyle, IFigure figure)
    {
        base.ApplyToWpfStyle(existingStyle, figure);
        IBrush brush = Fill;
        if (!IsFilled)
        {
            brush = null;
        }
        else if (Texture != FillTexture.None && Fill != null)
        {
            // the pale spots show the paper the figure is on (a sample glyph: the theme's)
            var paper = figure?.Drawing?.Background;
            brush = FillTextures.Brush(Texture, FillTextures.ColorOf(Fill), paper != null ? FillTextures.ColorOf(paper) : AppTheme.Current.Paper);
        }
        var fillSetter = new Setter(Shape.FillProperty, brush);
        existingStyle.Setters.Add(fillSetter);
        var miterLimitSetter = new Setter(Shape.StrokeMiterLimitProperty, 1.0);
        existingStyle.Setters.Add(miterLimitSetter);
    }
}