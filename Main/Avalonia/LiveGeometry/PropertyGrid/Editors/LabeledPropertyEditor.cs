using System;
using Avalonia;
using Avalonia.Controls;
using Avalonia.Layout;
using Avalonia.Interactivity;
using GuiLabs.Undo;

namespace LiveGeometry;

public abstract partial class LabeledValueEditor : Grid
{
    public LabeledValueEditor()
    {
        this.ColumnDefinitions.Add(new ColumnDefinition()
        {
            Width = GridLength.Auto,
            MinWidth = 60,
            // all rows of a property grid share the width of the label column
            SharedSizeGroup = "PropertyGridLabel"
        });
        this.ColumnDefinitions.Add(new ColumnDefinition());
        this.HorizontalAlignment = HorizontalAlignment.Stretch;
        Label = new TextBlock();
        Label.VerticalAlignment = VerticalAlignment.Center;
        Label.Margin = new Thickness(2, 0, 12, 0);
        Label.SetValue(Grid.ColumnProperty, 0);
        var editor = CreateEditor();
        editor.SetValue(Grid.ColumnProperty, 1);
        this.Children.Add(Label);
        this.Children.Add(editor);
        this.Loaded += LabeledPropertyEditor_Loaded;
    }

    /// <summary>Takes the keyboard when it appears, as if its property said <see cref="PropertyGridFocusAttribute"/></summary>
    public bool FocusWhenLoaded { get; set; }

    void LabeledPropertyEditor_Loaded(object sender, RoutedEventArgs e)
    {
        if (FocusWhenLoaded || Value != null && Value.GetAttribute<PropertyGridFocusAttribute>() != null)
        {
            Focus();
        }
    }

    protected virtual void Focus()
    {

    }

    /// <summary>Puts the keyboard into the editor now (a tool panel asking for its first row again)</summary>
    public void TakeFocus()
    {
        Focus();
    }

    protected abstract UIElement CreateEditor();

    /// <summary>A small control after the editor, in a column of its own (the "+" that shows a segment's length on the drawing)</summary>
    public void AddTrailing(Control control)
    {
        // right after the editor, as a value's "+" is on its own row, not at the far edge
        ColumnDefinitions[1].Width = GridLength.Auto;
        ColumnDefinitions.Add(new ColumnDefinition() { Width = GridLength.Auto });
        control.SetValue(Grid.ColumnProperty, ColumnDefinitions.Count - 1);
        control.VerticalAlignment = VerticalAlignment.Center;
        Children.Add(control);
    }

    /// <summary>
    /// Another row's editor right after the caption, in the caption's column
    /// (<see cref="PropertyGridBesideCaptionAttribute"/>): the Filled check box beside "Fill"
    /// </summary>
    public void AddBesideCaption(LabeledValueEditor guest)
    {
        guest.ShowWithoutCaption();

        // one panel for the caption and all that go beside it (a path's Filled, and the
        // Outlined it has from every figure and never shows)
        if (captionPanel == null)
        {
            captionPanel = new StackPanel()
            {
                Orientation = Orientation.Horizontal,
                VerticalAlignment = VerticalAlignment.Center
            };
            captionPanel.SetValue(Grid.ColumnProperty, 0);
            Children.Remove(Label);
            captionPanel.Children.Add(Label);
            Children.Insert(0, captionPanel);
        }

        captionPanel.Children.Add(guest);
    }

    StackPanel captionPanel;

    /// <summary>The editor by itself, as wide as it is: what goes beside another row's caption, which says its name in a tooltip</summary>
    protected virtual void ShowWithoutCaption()
    {
        Label.IsVisible = false;
        ColumnDefinitions[0].SharedSizeGroup = null;
        ColumnDefinitions[0].MinWidth = 0;
        ColumnDefinitions[1].Width = GridLength.Auto;
        HorizontalAlignment = HorizontalAlignment.Left;
        VerticalAlignment = VerticalAlignment.Center;
        Margin = new Thickness(0, 0, 12, 0);
        ToolTip.SetTip(this, Value?.DisplayName);
    }

    /// <summary>
    /// The label over the editor instead of beside it, the editor as wide as the row: a
    /// text box in a narrow place (the foot of the Figure List), where the label's column
    /// would leave it a few words a line
    /// </summary>
    public void PutLabelAbove()
    {
        RowDefinitions.Add(new RowDefinition() { Height = GridLength.Auto });
        RowDefinitions.Add(new RowDefinition() { Height = GridLength.Auto });
        Label.VerticalAlignment = VerticalAlignment.Top;
        Label.Margin = new Thickness(2, 4, 0, 2);
        foreach (var child in Children)
        {
            if (child != Label)
            {
                Grid.SetRow(child, 1);
                Grid.SetColumn(child, 0);
                Grid.SetColumnSpan(child, ColumnDefinitions.Count);
            }
        }
    }

    public TextBlock Label { get; set; }

    IValueProvider mValue;
    public IValueProvider Value
    {
        get => mValue;
        set
        {
            if (mValue != null)
            {
                mValue.ValueChanged -= mValue_ValueChanged;
            }
            mValue = value;
            if (mValue != null)
            {
                mValue.ValueChanged += mValue_ValueChanged;
                OnValueSet();
            }
        }
    }

    public ActionManager ActionManager { get; set; }

    protected virtual void mValue_ValueChanged()
    {
        if (guard)
        {
            return;
        }
        guard = true;
        UpdateEditor();
        guard = false;
    }

    private bool guard = false;
    protected virtual void OnValueSet()
    {
        if (guard)
        {
            return;
        }
        guard = true;
        Label.Text = Value.DisplayName;
        InitCore();
        UpdateEditor();
        guard = false;
    }

    protected virtual void InitCore()
    {
    }

    protected virtual object GetValue()
    {
        return Value.GetValue<object>();
    }

    protected T GetValue<T>()
    {
        object result = GetValue();
        T typedResult = default(T);
        if (result != null)
        {
            typedResult = (T)result;
        }
        return typedResult;
    }

    public abstract void UpdateEditor();

    protected virtual ValidationResult Validate(object value)
    {
        return new ValidationResult()
        {
            IsValid = true,
            Value = value
        };
    }

    /// <summary>
    /// Whether a run of edits is one undo step: the letters typed into a box, the places a
    /// slider or a color picker is dragged through. An editor of single choices (a check
    /// box, a list) says no: each choice is a step.
    /// </summary>
    protected virtual bool CoalescesEdits => true;

    // the run of edits under way: sets of one run are one undo step (if CoalescesEdits)
    object editRun = new object();

    /// <summary>
    /// The user is done with a value (Enter, leaving the box): what is typed next is
    /// another undo step. Every editor starts with a run of its own, so edits made
    /// before and after the grid showed something else never join either.
    /// </summary>
    protected void EndEditRun()
    {
        editRun = new object();
    }

    protected virtual void SetValue(object value)
    {
        if (guard || value == null)
        {
            return;
        }

        var validation = Validate(value);
        if (!validation.IsValid)
        {
            return;
        }
        value = validation.Value;

        // Avalonia raises a TextBox's TextChanged through the dispatcher, after UpdateEditor
        // has set the text and let go of the guard: without this, showing a figure in the
        // grid recorded one undo step per text row, setting what was already set
        if (Value != null && Equals(Value.GetValue<object>(), value))
        {
            return;
        }

        if (Value != null && Value.CanSetValue)
        {
            guard = true;
            try
            {
                if (ActionManager != null)
                {
                    Actions.SetProperty(ActionManager, Value, value, CoalescesEdits, editRun);
                }
                else
                {
                    Value.SetValue(value);
                }
            }
            catch (Exception)
            {
            }
            finally
            {
                guard = false;
            }
        }
    }
}
