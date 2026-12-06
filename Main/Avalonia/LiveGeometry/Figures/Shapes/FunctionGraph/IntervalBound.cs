using System;
using System.Collections.Generic;

namespace LiveGeometry;

/// <summary>
/// One end of the interval of x a function graph is drawn over, or an area under a graph
/// is taken over (<see cref="FunctionGraph.From"/>, <see cref="GraphArea.From"/>): an
/// expression for x, or the name of a point, which stands for its X. Empty, it is no end:
/// the graph goes on past the window on that side.
/// </summary>
public class IntervalBound
{
    readonly IFigure owner;
    Func<double> value;

    public IntervalBound(IFigure owner)
    {
        this.owner = owner;
    }

    /// <summary>What was typed: "2", "a + 1", "A", "A.X"; empty for no end</summary>
    public string Text { get; private set; } = "";

    /// <summary>Whether there is no end on this side</summary>
    public bool IsOpen => Text.IsEmpty();

    /// <summary>Whether the text has compiled, or there is none to compile</summary>
    public bool IsCompiled => IsOpen || value != null;

    /// <summary>The figures the text names, as it compiled last</summary>
    public IReadOnlyList<IFigure> Dependencies { get; private set; } = [];

    /// <summary>The text as it stands, compiled again by the owner when it is asked for (<see cref="Compile"/>)</summary>
    public void SetText(string text)
    {
        Text = text?.Trim() ?? "";
        value = null;
        Dependencies = [];
    }

    /// <summary>Where the end is: x; not a number when it has none now (a point that doesn't exist) or the text doesn't compile</summary>
    public double Value
    {
        get
        {
            if (value == null)
            {
                return double.NaN;
            }

            try
            {
                double result = value();
                return result.IsValidValue() ? result : double.NaN;
            }
            catch (Exception)
            {
                return double.NaN;
            }
        }
    }

    /// <summary>Compiles the text in the owner's drawing; true when it compiled or there is none</summary>
    public bool Compile()
    {
        value = null;
        Dependencies = [];
        if (IsOpen || owner.Drawing == null)
        {
            return IsOpen;
        }

        var result = Compile(owner.Drawing, Text, figure => !figure.DependsOn(owner));
        if (!result.IsSuccess)
        {
            return false;
        }

        value = result.Expression;
        Dependencies = result.Dependencies;
        return true;
    }

    /// <summary>
    /// The text as a number: an expression, or the name of a point alone, which is its X
    /// ("A" is "A.X": an end is said by a point more often than by a number)
    /// </summary>
    public static CompileResult Compile(Drawing drawing, string text, Predicate<IFigure> isFigureAllowed)
    {
        var result = Compiler.Instance.CompileExpression(drawing, text, isFigureAllowed);
        if (result.IsSuccess || text.IsEmpty())
        {
            return result;
        }

        var asPoint = Compiler.Instance.CompileExpression(drawing, text.Trim() + ".X", isFigureAllowed);
        return asPoint.IsSuccess ? asPoint : result;
    }

    /// <summary>The text follows renamed figures; the compiled value holds the figures already</summary>
    public void Rename(ExpressionRenamer renamer)
    {
        if (!IsOpen)
        {
            Text = renamer.Rewrite(Text, isFunction: false);
        }
    }

    public override string ToString()
    {
        return Text;
    }
}
