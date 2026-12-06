using Avalonia.Controls;

namespace LiveGeometry;

/// <summary>
/// Picked by <c>[PropertyGridPreferredEditor("IntervalBound")]</c> on a string: an end of the
/// interval of a function graph or of the area under one (<see cref="IntervalBound"/>). An
/// expression for x or the name of a point; a click on a point puts its X in. Either end may
/// be left empty: a graph has no end on that side, an area takes the graph's. While the box
/// is empty it shows, grayed, what that means (<see cref="IIntervalBoundPlaceholders"/>).
/// </summary>
public class IntervalBoundEditorFactory : BaseValueEditorFactory<IntervalBoundEditor, string>
{
    public IntervalBoundEditorFactory()
    {
        // after the plain string editor: only the attribute chooses this one
        LoadOrder = 1;
    }
}

public class IntervalBoundEditor : StringEditor, IExpressionHost
{
    protected override TextBox CreateTextBoxCore()
    {
        return new ExpressionTextBox() { Host = this };
    }

    public IFigure Owner => Value?.Parent as IFigure;

    public Drawing Drawing => Owner?.Drawing;

    public InsertContext Context => InsertContext.PointX;

    public override void UpdateEditor()
    {
        base.UpdateEditor();
        TextBox.PlaceholderText =(Value?.Parent as IIntervalBoundPlaceholders)?.PlaceholderOf(Value.Name);
    }

    protected override void OnEnter()
    {
        ((ExpressionTextBox)TextBox).EndEditing();
    }

    protected override ValidationResult Validate(object value)
    {
        string source = value?.ToString() ?? "";
        var owner = Owner;
        if (owner?.Drawing == null)
        {
            return base.Validate(value);
        }

        string error = null;
        if (source.Trim().Length > 0)
        {
            var result = IntervalBound.Compile(owner.Drawing, source, figure => !figure.DependsOn(owner));
            error = result.IsSuccess ? null : result.GetErrorText();
        }

        return new ValidationResult()
        {
            IsValid = error == null,
            Value = source,
            Error = error
        };
    }
}

/// <summary>
/// What an empty end of an interval stands for, shown grayed in its box while it is empty:
/// −∞ and ∞ for a graph, the graph's own end for an area under it
/// </summary>
public interface IIntervalBoundPlaceholders
{
    /// <summary>For the row of a property ("From", "To"); null for none</summary>
    string PlaceholderOf(string propertyName);
}
