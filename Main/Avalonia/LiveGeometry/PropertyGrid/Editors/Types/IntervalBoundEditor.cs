using Avalonia.Controls;

namespace LiveGeometry;

/// <summary>
/// Picked by <c>[PropertyGridPreferredEditor("IntervalBound")]</c> on a string: an end of the
/// interval of a function graph or of the area under one (<see cref="IntervalBound"/>). An
/// expression for x or the name of a point; a click on a point puts its X in. A graph's
/// end may be left empty (no end on that side), an area's may not.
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
    public const string EmptyError = "Type a number, or the name of a point.";

    protected override TextBox CreateTextBoxCore()
    {
        return new ExpressionTextBox() { Host = this };
    }

    public IFigure Owner => Value?.Parent as IFigure;

    public Drawing Drawing => Owner?.Drawing;

    public InsertContext Context => InsertContext.PointX;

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
        if (source.Trim().Length == 0)
        {
            error = owner is GraphArea ? EmptyError : null;
        }
        else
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
