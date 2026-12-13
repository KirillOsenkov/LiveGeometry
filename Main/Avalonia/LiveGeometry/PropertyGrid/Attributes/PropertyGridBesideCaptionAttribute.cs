using System;

namespace LiveGeometry;

/// <summary>
/// The property has no row of its own on the page: its editor is put beside the caption
/// of the named row, without a caption (the Filled check box beside "Fill"), and its name
/// is the editor's tooltip. Where the page has no such row, it is a row like any other.
/// </summary>
[AttributeUsage(AttributeTargets.Property)]
public class PropertyGridBesideCaptionAttribute : Attribute
{
    public PropertyGridBesideCaptionAttribute(string rowName)
    {
        RowName = rowName;
    }

    /// <summary>The name of the property whose row it goes into</summary>
    public string RowName { get; }
}
