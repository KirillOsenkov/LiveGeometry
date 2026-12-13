using System.Collections.Generic;
using System.Linq;
using Avalonia;
using Avalonia.Controls;
using Avalonia.Controls.Templates;
using Avalonia.Layout;
using Avalonia.Media;

namespace LiveGeometry;

public class StylePickerEditorFactory : BaseValueEditorFactory<StylePickerEditor>
{
    public override bool SupportsValue(IValueProvider value)
    {
        return value.Type == typeof(IFigureStyle) && base.SupportsValue(value);
    }
}

public class StylePropertyValueProvider : PropertyValue
{
    public override string GetSignature()
    {
        string result = Name + CanSetValue.ToString() + Type.ToString();
        if (Name == "StyleDisplay" && Parent != null)
        {
            result += StyleManager.GetStyleType(Parent.GetType());
        }
        return result;
    }

    /// <summary>The style of a figure that has a fill besides is its outline</summary>
    public override string DisplayName
    {
        get
        {
            return Name == nameof(FigureBase.StyleDisplay) && Parent is FigureBase { CanBeFilled: true, StyleIsFill: false }
                ? "Outline"
                : base.DisplayName;
        }
    }
}

/// <summary>
/// The Fill row of a figure: a fill picked for a figure that shows none ticks Filled too
/// (the setter does), and undo gives back both the fill and the tick.
/// </summary>
public class FillStyleValue : StylePropertyValueProvider, IRestorableValue
{
    public object CaptureState()
    {
        var figure = (FigureBase)Parent;
        return (figure.FillStyle, figure.Filled);
    }

    public void RestoreState(object state)
    {
        var figure = (FigureBase)Parent;
        var (fillStyle, filled) = ((IFigureStyle, bool))state;
        figure.FillStyle = fillStyle;
        figure.Filled = filled;
    }
}

/// <summary>
/// The row of pairs (<see cref="FigureBase.StylePairDisplay"/>): picking one gives the
/// figure's outline the line (every side of a polygon) and its inside the fill, and shows
/// both, in one undo step, which gives each back what it had.
/// </summary>
public class StylePairValue : PropertyValue, IRestorableValue
{
    public override bool CanSetValue => true;

    public override void SetValue<T>(T value)
    {
        if (!(value is StylePair pair))
        {
            return;
        }

        var figure = (FigureBase)Parent;
        foreach (var outlined in Outlines(figure))
        {
            outlined.Style = pair.Line;
        }

        if (!figure.StyleIsFill)
        {
            figure.Outlined = true;
        }

        figure.FillStyle = pair.Fill;
        figure.Filled = true;
        figure.RaiseLookChanged();
    }

    /// <summary>What carries the figure's outline: the figure itself, or the segments along a polygon's sides</summary>
    static IEnumerable<IFigure> Outlines(FigureBase figure)
    {
        return figure.StyleIsFill ? PolygonSides.Of(figure) : new IFigure[] { figure };
    }

    public object CaptureState()
    {
        var figure = (FigureBase)Parent;
        return (
            Outlines(figure).Select(outlined => (outlined, outlined.Style)).ToList(),
            figure.Outlined,
            figure.FillStyle,
            figure.Filled);
    }

    public void RestoreState(object state)
    {
        var figure = (FigureBase)Parent;
        var (lines, outlined, fillStyle, filled) = ((List<(IFigure, IFigureStyle)>, bool, IFigureStyle, bool))state;
        foreach (var (side, style) in lines)
        {
            side.Style = style;
        }

        if (!figure.StyleIsFill)
        {
            figure.Outlined = outlined;
        }

        figure.FillStyle = fillStyle;
        figure.Filled = filled;
        figure.RaiseLookChanged();
    }
}

public class StylePairEditorFactory : BaseValueEditorFactory<StylePairEditor, StylePair>
{
}

/// <summary>
/// The pairs as a grid of samples, eight to a row like the styles (<see cref="StylePickerEditor.CellSize"/>):
/// each a triangle outlined in the pair's line and filled with its fill
/// </summary>
public class StylePairEditor : SelectorValueEditor, IValueEditor
{
    public override void FillList()
    {
        var figure = Value.Parent as FigureBase
            ?? (Value as CompositeValueProvider)?.InnerList[0].Parent as FigureBase;
        var manager = figure?.Drawing?.StyleManager;
        Items = manager == null ? new List<FrameworkElement>() : manager.GetPairs().Select(GetGlyph).ToList();
        base.FillList();
    }

    protected override Selector CreateSelector()
    {
        return new ListBox()
        {
            MaxHeight = 300
        };
    }

    static FrameworkElement GetGlyph(StylePair pair)
    {
        var polygon = Factory.CreatePolygonShape();
        polygon.Points = new PointCollection()
        {
            new Point(0, 20),
            new Point(10, 0),
            new Point(20, 20)
        };
        StyleExtensions.Apply(figure: null, polygon, pair.Line, pair.Fill, outlined: true);
        polygon.HorizontalAlignment = HorizontalAlignment.Center;
        polygon.VerticalAlignment = VerticalAlignment.Center;
        var result = new Grid()
        {
            Width = StylePickerEditor.CellSize,
            Height = StylePickerEditor.CellSize
        };
        result.Children.Add(polygon);
        result.Tag = pair;
        return result;
    }

    protected override ValidationResult Validate(object value)
    {
        var result = new ValidationResult();
        if ((value as FrameworkElement)?.Tag is StylePair pair)
        {
            result.IsValid = true;
            result.Value = pair;
        }

        return result;
    }

    public override void UpdateEditor()
    {
        var value = GetValue();
        ShowSelected(item => value != null && value.Equals((item as FrameworkElement).Tag));
    }
}

public class StylePickerEditor : SelectorValueEditor, IValueEditor
{
    /// <summary>
    /// 1. Get the type of the style being displayed
    /// 2. Get the list of all other styles like this one
    /// 3. Fill all the styles in the list
    /// </summary>
    public override void FillList()
    {
        IFigureStyle style = Value.GetValue<IFigureStyle>();
        if (style == null && Value is CompositeValueProvider)
        {
            style = (Value as CompositeValueProvider).InnerList[0].GetValue<IFigureStyle>();
        }

        if (style == null)
        {
            base.FillList();
            return;
        }

        IEnumerable<IFigureStyle> allStyles = style.GetCompatibleStyles();

        // the fills for a fill (a figure's Fill row beside its Outline), else the styles
        // a figure of the kind takes
        IFigure figure = Value.Parent as IFigure;
        if (figure != null && style is FillStyle)
        {
            allStyles = style.StyleManager.GetStyles<FillStyle>()
                .Where(candidate => StyleManager.IsOffered(candidate, figure));
        }
        else if (figure != null && style != null)
        {
            allStyles = style.StyleManager.GetSupportedStyles(figure)
                .Where(candidate => StyleManager.IsOffered(candidate, figure));
        }

        // text styles are a list, each its name in its own look over what it is for: as
        // swatches they all said "Text", and two of them looked the same
        // (and the row's caption beside the first of them, not halfway down the list)
        bool isText = style is TextStyle;
        if (isText)
        {
            Selector.ItemsPanel = new FuncTemplate<Panel>(() => new StackPanel());
            Label.VerticalAlignment = VerticalAlignment.Top;
            Label.Margin = new Thickness(2, 10, 12, 0);
        }
        else
        {
            Selector.ClearValue(ItemsControl.ItemsPanelProperty);
            Label.VerticalAlignment = VerticalAlignment.Center;
            Label.Margin = new Thickness(2, 0, 12, 0);
        }

        Items = allStyles.Select(s => s is TextStyle textStyle && isText ? GetTextRow(textStyle) : GetGlyph(s)).ToList();
        base.FillList();
    }

    /// <summary>
    /// The side of the square every sample sits in, whatever its size: the picker is a
    /// grid, eight to a row (the list is at most 340 wide, and an item takes 3 more), as
    /// many as the default styles of a kind have in a row (<see cref="StyleHue"/>)
    /// </summary>
    public const double CellSize = 36;

    protected override Selector CreateSelector()
    {
        return new ListBox()
        {
            MaxHeight = 300
        };
    }

    private FrameworkElement GetGlyph(IFigureStyle s)
    {
        var content = s.GetSampleGlyph();
        content.HorizontalAlignment = HorizontalAlignment.Center;
        content.VerticalAlignment = VerticalAlignment.Center;
        var result = new Grid()
        {
            Width = CellSize,
            Height = CellSize
        };
        result.Children.Add(content);
        result.Tag = s;
        return result;
    }

    /// <summary>A heading of 30 shows as big as this in the list</summary>
    const double MaxSampleFontSize = 24;

    private FrameworkElement GetTextRow(TextStyle style)
    {
        var sample = (TextBlock)style.GetSampleGlyph();
        sample.Text = style.Name;
        sample.FontSize = System.Math.Min(sample.FontSize, MaxSampleFontSize);
        var purpose = new TextBlock()
        {
            Text = StyleManager.DescribeTextStyle(style.Name),
            FontSize = 12,
            TextWrapping = TextWrapping.Wrap,
            MaxWidth = 300
        };
        purpose.BindTheme(TextBlock.ForegroundProperty, nameof(AppTheme.TextMuted));
        var result = new StackPanel()
        {
            Margin = new Thickness(8, 4, 8, 6)
        };
        result.Children.Add(sample);
        result.Children.Add(purpose);
        result.Tag = style;
        return result;
    }

    protected override ValidationResult Validate(object value)
    {
        IFigureStyle style = (value as FrameworkElement).Tag as IFigureStyle;
        var result = new ValidationResult();
        if (style != null)
        {
            result.IsValid = true;
            result.Value = style;
        }
        return result;
    }

    public override void UpdateEditor()
    {
        var value = GetValue();
        ShowSelected(item => value != null && (item as FrameworkElement).Tag == value);
    }
}
