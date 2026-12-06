using System.ComponentModel;
using Avalonia.Controls;
using Avalonia.Input;
using Avalonia.Layout;

namespace LiveGeometry;

[Category(BehaviorCategories.Coordinates)]
[Order(1)]
public class FunctionGraphCreator : Behavior
{
    [PropertyGridName("Function graph")]
    public class Dialog : ToolPanel, INotifyPropertyChanged, IIntervalBoundPlaceholders
    {
        /// <summary>As on the graph's page: an empty From is no end on the left, an empty To none on the right</summary>
        public string PlaceholderOf(string propertyName)
        {
            return propertyName == nameof(From) ? "−∞" : propertyName == nameof(To) ? "∞" : null;
        }

        public event PropertyChangedEventHandler PropertyChanged;

        public Dialog(FunctionGraphCreator parent)
        {
            this.parent = parent;
        }

        FunctionGraphCreator parent;

        [PropertyGridVisible]
        [PropertyGridFocus]
        [PropertyGridEvent("KeyDown", "Func_KeyDown")]
        [PropertyGridName("f(x) = ")]
        [PropertyGridPreferredEditor("Function")]
        public string Func { get; set; }

        /// <summary>Where the graph starts, as on its page (<see cref="FunctionGraph.From"/>); empty, it has no end on the left</summary>
        [PropertyGridVisible]
        [PropertyGridEvent("KeyDown", "Func_KeyDown")]
        [PropertyGridName("From x = ")]
        [PropertyGridPreferredEditor("IntervalBound")]
        public string From { get; set; }

        /// <summary>Where the graph ends (<see cref="FunctionGraph.To"/>); empty, it has no end on the right</summary>
        [PropertyGridVisible]
        [PropertyGridEvent("KeyDown", "Func_KeyDown")]
        [PropertyGridName("To x = ")]
        [PropertyGridPreferredEditor("IntervalBound")]
        public string To { get; set; }

        internal void Func_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.Key == Avalonia.Input.Key.Escape)
            {
                Cancel();
                e.Handled = true;
            }
            else if (e.Key == Avalonia.Input.Key.Enter)
            {
                Plot();
                e.Handled = true;
            }
        }

        [PropertyGridVisible]
        [PropertyGridIcon(PropertyGridIcon.Check)]
        public void Plot()
        {
            // a function or an end that doesn't compile stays in its box to be fixed, with
            // what's wrong under it; a plotted graph leaves the boxes empty for the next
            var result = Compiler.Instance.CompileFunction(parent.Drawing, Func);
            ReportError(nameof(Func), result.GetErrorText(whenEmpty: EmptyFunctionError));
            bool fromCompiles = CompileBound(nameof(From), From);
            bool toCompiles = CompileBound(nameof(To), To);
            if (result.IsSuccess && fromCompiles && toCompiles)
            {
                parent.PlotFunction(Func, From, To);
                Func = "";
                From = "";
                To = "";
                PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(nameof(Func)));
                PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(nameof(From)));
                PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(nameof(To)));
            }
        }

        /// <summary>Whether an end compiles: empty does (no end on that side)</summary>
        bool CompileBound(string propertyName, string text)
        {
            if (text.IsEmpty())
            {
                ReportError(propertyName, null);
                return true;
            }

            var result = IntervalBound.Compile(parent.Drawing, text, isFigureAllowed: null);
            ReportError(propertyName, result.GetErrorText());
            return result.IsSuccess;
        }

        /// <summary>Escape, a click on the canvas; no button, the panel's cross does the same</summary>
        public void Cancel()
        {
            parent.AbortAndSetDefaultTool();
        }
    }

    public override object PropertyBag
    {
        get
        {
            if (PropertyDialog == null)
            {
                PropertyDialog = new Dialog(this);
            }
            return PropertyDialog;
        }
    }

    protected Dialog PropertyDialog;

    public const string EmptyFunctionError = "Type an expression in x, such as sin(x).";

    /// <summary>Adds the graph of a function that compiles, between ends that compile or are empty</summary>
    protected void PlotFunction(string function, string from, string to)
    {
        var graph = CreateFunctionGraph();
        graph.Drawing = Drawing;
        graph.FunctionText = function;
        graph.From = from ?? "";
        graph.To = to ?? "";
        Actions.Add(Drawing, graph);
    }

    protected virtual FunctionGraph CreateFunctionGraph()
    {
        return new FunctionGraph();
    }

    public override void MouseDown(object sender, MouseButtonEventArgs e)
    {
        PropertyDialog.Cancel();
    }

    public override string Name => "Function";

    public override string HintText => "Enter an expression that depends on x, such as sin(x) or x * x - 3";

    public override FrameworkElement CreateIcon()
    {
        var text = new TextBlock()
        {
            Text = "y=f(x)",
            FontSize = 13,
            HorizontalAlignment = HorizontalAlignment.Center,
            VerticalAlignment = VerticalAlignment.Center
        };
        text.BindTheme(TextBlock.ForegroundProperty, nameof(AppTheme.Ink));
        var grid = new Grid()
        {
            MinWidth = IconBuilder.IconSize,
            MinHeight = IconBuilder.IconSize,
        };
        grid.Children.Add(text);
        return grid;
    }
}
