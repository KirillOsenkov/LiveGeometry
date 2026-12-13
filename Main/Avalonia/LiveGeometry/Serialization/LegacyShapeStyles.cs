using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Xml.Linq;

namespace LiveGeometry;

/// <summary>
/// Brings the XML of a drawing from before 2026-12-13 up to date before it is read. Until
/// then a shape had one style for its outline and its inside (<c>ShapeStyle</c>), and a
/// polygon drew its outline itself. Now the outline is a line style and the inside a fill
/// style, and a polygon's outline is the segments along its sides. So, in the XML:
/// every <c>ShapeStyle</c> becomes a <c>LineStyle</c> (where its stroke draws something)
/// and a <c>FillStyle</c> (where it fills); a figure that named it, or one of the default
/// shape styles of then (<see cref="StyleManager.LegacyShapeNames"/>), names the two and
/// says Filled and Outlined where its kind isn't so by itself; and a polygon drawn with
/// a stroke gets a segment in that line along every side that has none. What is saved
/// afterwards is the new format; a file in it is left as it is. The player does the same
/// (<c>serialization/legacyShapeStyles.js</c>).
/// </summary>
public static class LegacyShapeStyles
{
    /// <param name="root">A drawing, a tool's definition (both with Styles and Figures), or a list of figures</param>
    /// <returns>The names of the line and fill styles made of the file's shape styles; none for a file that needed nothing</returns>
    public static IReadOnlyList<string> Upgrade(XElement root)
    {
        var figures = root.Element("Figures") ?? root;
        var styles = root.Element("Styles");
        var looks = new Dictionary<string, (string Line, string Fill)>();
        if (styles != null)
        {
            SplitStyles(styles, looks);
        }

        var ownStyles = new Dictionary<string, string>();
        foreach (var style in styles?.Elements() ?? Enumerable.Empty<XElement>())
        {
            var name = (string)style.Attribute("Name");
            if (name != null)
            {
                ownStyles[name] = style.Name.LocalName;
            }
        }

        (string Line, string Fill)? LookOf(string name)
        {
            if (looks.TryGetValue(name, out var look))
            {
                return look;
            }

            return ownStyles.ContainsKey(name) ? null : StyleManager.LegacyShapeNames(name);
        }

        bool IsFill(string name)
        {
            return ownStyles.TryGetValue(name, out var kind)
                ? kind == nameof(FillStyle)
                : StyleManager.GetNewDrawingDefault(name) is FillStyle;
        }

        // how wide the line of that name is drawn, 0 for one that draws nothing: the
        // file's own style, else the default of the name
        double WidthOf(string name)
        {
            var own = styles?.Elements().FirstOrDefault(style => (string)style.Attribute("Name") == name);
            if (own != null)
            {
                return Alpha((string)own.Attribute("Color")) == 0 ? 0 : TryReadDouble((string)own.Attribute("StrokeWidth")) ?? 1;
            }

            return StyleManager.GetNewDrawingDefault(name) is LineStyle line ? line.StrokeWidth : 1;
        }

        var sides = new SideMaker(figures, WidthOf);

        foreach (var figure in figures.Elements().ToList())
        {
            var type = DrawingDeserializer.FindType(figure.Name.LocalName);
            if (type == null)
            {
                continue;
            }

            UpgradeBelow(figure, LookOf);

            // a figure without a style had the default of its kind, which was a shape
            // style for some kinds: where the file has its own under that name, that one
            string styleName = (string)figure.Attribute("Style");
            if (styleName == null && OldDefaultOf(type) is string oldDefault && looks.ContainsKey(oldDefault))
            {
                styleName = oldDefault;
            }

            if (styleName == null)
            {
                continue;
            }

            var look = LookOf(styleName);
            if (typeof(PolygonBase).IsAssignableFrom(type))
            {
                // a polygon says its Fill now, never a Style: this one is from before. A
                // line style was its outline alone.
                string line = look != null ? look.Value.Line : IsFill(styleName) ? null : styleName;
                string fill = look != null ? look.Value.Fill : IsFill(styleName) ? styleName : null;
                figure.SetAttributeValue("Style", null);
                if (fill != null)
                {
                    figure.SetAttributeValue("Fill", fill);
                }
                else
                {
                    figure.SetAttributeValue("Filled", "false");
                }

                if (line != null)
                {
                    sides.AddSides(figure, line);
                }
            }
            else if (typeof(BezierPath).IsAssignableFrom(type))
            {
                // the path's style was its inside's; its outline is its sides, as it was
                string fill = look != null ? look.Value.Fill : IsFill(styleName) ? styleName : null;
                figure.SetAttributeValue("Style", null);
                if (fill != null)
                {
                    figure.SetAttributeValue("Fill", fill);
                }
                else if (look != null)
                {
                    figure.Attribute("Filled")?.Remove();
                }
            }
            else if (FigureLooks.CanBeFilled(type))
            {
                // a line style alone is what it says now too: left as it is
                if (look == null && !IsFill(styleName))
                {
                    continue;
                }

                string line = look?.Line;
                string fill = look != null ? look.Value.Fill : styleName;
                figure.SetAttributeValue("Style", line);
                SetUnlessDefault(figure, "Outlined", line != null, FigureLooks.OutlinedByDefault(type));
                if (fill != null)
                {
                    figure.SetAttributeValue("Fill", fill);
                }

                SetUnlessDefault(figure, "Filled", fill != null, FigureLooks.FilledByDefault(type));
            }
            else if (look != null)
            {
                // a figure without an inside (an arc, a vector): the line of the look
                figure.SetAttributeValue("Style", look.Value.Line);
            }

            OrderLook(figure);
        }

        NameFillsAlone(styles, figures, looks);
        return looks.Values.SelectMany(look => new[] { look.Line, look.Fill }).Where(name => name != null).ToList();
    }

    /// <summary>
    /// A shape style that was a stroke and a fill came to two styles, Name and NameFill.
    /// Where no figure draws its outline in the line after all (a polygon whose sides were
    /// drawn already, a path, whose outline is its sides), the line is left out and the
    /// fill, the only style made of it, has the name alone.
    /// </summary>
    static void NameFillsAlone(XElement styles, XElement figures, Dictionary<string, (string Line, string Fill)> looks)
    {
        if (styles == null)
        {
            return;
        }

        var named = new HashSet<string>(figures.Descendants().Attributes("Style").Select(attribute => attribute.Value));
        XElement StyleOf(string name) => styles.Elements().FirstOrDefault(style => (string)style.Attribute("Name") == name);
        foreach (var pair in looks.ToList())
        {
            var (line, fill) = pair.Value;
            if (line == null || fill == null || named.Contains(line))
            {
                continue;
            }

            StyleOf(line)?.Remove();
            string name = pair.Key;
            var defaultStyle = StyleManager.GetNewDrawingDefault(name);
            if (fill != name && name.Length > 0 && StyleOf(name) == null && (defaultStyle == null || defaultStyle is FillStyle))
            {
                StyleOf(fill)?.SetAttributeValue("Name", name);
                foreach (var attribute in figures.Descendants().Attributes("Fill").Where(attribute => attribute.Value == fill))
                {
                    attribute.Value = name;
                }

                fill = name;
            }

            looks[name] = (null, fill);
        }
    }

    static readonly string[] LeadingAttributes = ["Name", "Visible", "Locked", "Auxiliary"];

    /// <summary>
    /// The attributes that say a figure's look, where a save writes them (FigureBase.WriteXml):
    /// Style, Fill, Outlined and Filled after the name and what says whether the figure
    /// shows and can be dragged. Set as the upgrade went, they came last, and the first
    /// save moved them. A Bezier path's Filled is its own, written among its own attributes.
    /// </summary>
    static void OrderLook(XElement figure)
    {
        bool isPath = figure.Name.LocalName == nameof(BezierPath);
        var attributes = figure.Attributes().ToList();
        var look = new[] { "Style", "Fill", "Outlined", "Filled" }
            .Where(name => !(isPath && name == "Filled"))
            .Select(name => attributes.FirstOrDefault(attribute => attribute.Name == name))
            .Where(attribute => attribute != null)
            .ToList();
        if (look.Count == 0)
        {
            return;
        }

        var rest = attributes.Except(look).ToList();
        int index = 0;
        while (index < rest.Count && LeadingAttributes.Contains(rest[index].Name.LocalName))
        {
            index++;
        }

        rest.InsertRange(index, look);
        figure.ReplaceAttributes(rest);
    }

    /// <summary>The shape style a figure of the type had without saying so, where its default was one; null for a kind whose default was a line</summary>
    static string OldDefaultOf(System.Type type)
    {
        return typeof(GraphArea).IsAssignableFrom(type) ? "GradientGreenOutline"
            : typeof(Region).IsAssignableFrom(type) ? "BlueShape"
            : typeof(EllipseArcBase).IsAssignableFrom(type) && typeof(IShapeWithInterior).IsAssignableFrom(type) ? "OutlinedShape"
            : typeof(PolygonBase).IsAssignableFrom(type) || typeof(BezierPath).IsAssignableFrom(type) ? StyleManager.ShapeStyleName
            : null;
    }

    /// <summary>The style of the parts of an area under a graph that are below the axis: a line and a fill too</summary>
    static void UpgradeBelow(XElement figure, System.Func<string, (string Line, string Fill)?> lookOf)
    {
        var below = figure.Element("Below");
        var belowStyle = below?.Attribute("Style");
        var found = belowStyle == null ? null : lookOf(belowStyle.Value);
        if (found == null)
        {
            return;
        }

        var look = found.Value;
        if (look.Line != null)
        {
            belowStyle.Value = look.Line;
        }
        else
        {
            belowStyle.Remove();
        }

        if (look.Fill != null)
        {
            below.SetAttributeValue("Fill", look.Fill);
        }
    }

    static void SetUnlessDefault(XElement figure, string attribute, bool value, bool byDefault)
    {
        figure.SetAttributeValue(attribute, value == byDefault ? null : value ? "true" : "false");
    }

    static readonly string[] LineProperties = ["Color", "StrokeWidth", "Dash"];
    static readonly string[] FillProperties = ["Fill", "Texture"];

    /// <summary>
    /// Every ShapeStyle of the file in its place as a LineStyle, a FillStyle, or both,
    /// and under its name what they are called: the line keeps the name where there is one,
    /// the fill is NameFill beside it and keeps the name alone (<see cref="NameFillsAlone"/>
    /// gives it the name back where the line turns out to be no figure's)
    /// </summary>
    static void SplitStyles(XElement styles, Dictionary<string, (string Line, string Fill)> looks)
    {
        var taken = new HashSet<string>(styles.Elements().Select(style => (string)style.Attribute("Name")).Where(name => name != null));
        foreach (var shape in styles.Elements(nameof(ShapeStyle)).ToList())
        {
            string name = (string)shape.Attribute("Name") ?? "";
            var themes = shape.Elements().Where(child => AppTheme.ByName(child.Name.LocalName) != null).ToList();

            bool widthDraws = !(TryReadDouble((string)shape.Attribute("StrokeWidth")) <= 0);
            bool strokeDraws = widthDraws
                && (Alpha((string)shape.Attribute("Color")) != 0 || themes.Any(theme => theme.Attribute("Color") != null && Alpha((string)theme.Attribute("Color")) != 0));
            bool fillShows = shape.Element("Fill") != null
                || Alpha((string)shape.Attribute("Fill")) != 0
                || themes.Any(theme => theme.Element("Fill") != null || theme.Attribute("Fill") != null && Alpha((string)theme.Attribute("Fill")) != 0);
            bool filled = (string)shape.Attribute("IsFilled") != "false" && fillShows;

            // (a style called SomethingFill keeps that name for its fill)
            taken.Remove(name);
            bool fillKeepsName = !strokeDraws || name.EndsWith("Fill");
            string fillName = filled ? FreeName(fillKeepsName ? name : name + "Fill", "Fill", typeof(FillStyle), taken, isOriginalName: fillKeepsName) : null;
            bool lineKeepsName = !(filled && fillKeepsName);
            string lineName = strokeDraws ? FreeName(lineKeepsName ? name : name + "Line", "Line", typeof(LineStyle), taken, isOriginalName: lineKeepsName) : null;
            if (lineName != null)
            {
                shape.AddBeforeSelf(Part(shape, nameof(LineStyle), lineName, LineProperties, themes));
            }

            if (fillName != null)
            {
                shape.AddBeforeSelf(Part(shape, nameof(FillStyle), fillName, FillProperties, themes));
            }

            shape.Remove();
            looks[name] = (lineName, fillName);
        }
    }

    /// <summary>
    /// The name for a style made of a shape style: the one wanted, unless another style of
    /// the file has it or a default style of the drawing does (which a style of the file
    /// replaces by its name) - but a default of the same kind under the shape style's own
    /// name is the one it stood for, <c>Shape</c>. Else the name with the suffix (once), then
    /// numbered.
    /// </summary>
    static string FreeName(
        string wanted,
        string suffix,
        System.Type kind,
        HashSet<string> taken,
        bool isOriginalName = true)
    {
        bool IsFree(string name, bool original)
        {
            if (name.Length == 0 || taken.Contains(name))
            {
                return false;
            }

            var defaultStyle = StyleManager.GetNewDrawingDefault(name);
            return defaultStyle == null || original && defaultStyle.GetType() == kind;
        }

        string result = wanted;
        if (!IsFree(result, isOriginalName))
        {
            string stem = wanted.EndsWith(suffix) ? wanted : wanted + suffix;
            result = stem;
            for (int i = 2; !IsFree(result, original: false); i++)
            {
                result = stem + i.ToString(CultureInfo.InvariantCulture);
            }
        }

        taken.Add(result);
        return result;
    }

    /// <summary>A style of the kind with the properties named, from the shape style and from what it says for each theme</summary>
    static XElement Part(
        XElement shape,
        string kind,
        string name,
        string[] properties,
        List<XElement> themes)
    {
        var result = new XElement(kind, new XAttribute("Name", name));
        Copy(shape, result, properties);
        foreach (var theme in themes)
        {
            // An empty one only under a default's name: there it says that the style looks
            // the same under that theme, where the default would look otherwise. A style
            // of the file's own says nothing by it, and a save leaves it out.
            var themed = new XElement(theme.Name);
            Copy(theme, themed, properties);
            if (themed.HasAttributes || themed.HasElements || StyleManager.GetNewDrawingDefault(name) != null)
            {
                result.Add(themed);
            }
        }

        return result;
    }

    static void Copy(XElement from, XElement to, string[] properties)
    {
        foreach (var property in properties)
        {
            var attribute = from.Attribute(property);
            if (attribute != null)
            {
                to.SetAttributeValue(property, attribute.Value);
            }
        }

        // a gradient is a child element named after the property; after the attributes
        foreach (var property in properties)
        {
            var element = from.Element(property);
            if (element != null)
            {
                to.Add(new XElement(element));
            }
        }
    }

    /// <summary>
    /// The sides of the polygons that drew a stroke of their own. A polygon was drawn
    /// under every segment and over the polygons before it, so: a side without a visible
    /// segment gets one in the polygon's line; a side that an earlier polygon was given
    /// takes this one's line, unless that one's is wider and showed from under it; and a
    /// segment the file had along the side, which was drawn over the stroke, takes the
    /// line only where the stroke was the wider of the two, and so what was seen.
    /// </summary>
    public class SideMaker
    {
        readonly XElement figures;
        readonly System.Func<string, double> widthOf;
        readonly HashSet<string> names;
        readonly List<(List<string> Ends, XElement Segment)> drawn;
        readonly HashSet<XElement> made = new HashSet<XElement>();
        int number = 1;

        public SideMaker(XElement figures, System.Func<string, double> widthOf)
        {
            this.figures = figures;
            this.widthOf = widthOf;
            names = new HashSet<string>(figures.Elements().Select(figure => (string)figure.Attribute("Name")).Where(name => name != null));
            drawn = figures.Elements(nameof(Segment))
                .Where(segment => (string)segment.Attribute("Visible") != "false")
                .Select(segment => (segment.Elements("Dependency").Select(Key).ToList(), segment))
                .Where(side => side.Item1.Count == 2)
                .ToList();
        }

        static string Key(XElement dependency)
        {
            return (string)dependency.Attribute("Name") + "|" + (string)dependency.Attribute("Part");
        }

        static void SetLine(XElement side, string lineName)
        {
            side.SetAttributeValue("Style", lineName == StyleManager.LineStyleName ? null : lineName);
            OrderLook(side);
        }

        /// <summary>
        /// The name a segment on the two points has until somebody names it: AB, the points
        /// in the order they are named, AB2 where that is taken - so that the file says the
        /// name the segment has once it is read. Segment1 on a point that is a part of a figure.
        /// </summary>
        string NameOf(XElement from, XElement to)
        {
            string first = (string)from.Attribute("Name");
            string second = (string)to.Attribute("Name");
            if (from.Attribute("Part") == null && to.Attribute("Part") == null && !string.IsNullOrEmpty(first) && !string.IsNullOrEmpty(second))
            {
                string stem = FigureBase.ComparePointNames(first, second) <= 0 ? first + second : second + first;
                for (int i = 1; ; i++)
                {
                    string candidate = i == 1 ? stem : stem + i.ToString(CultureInfo.InvariantCulture);
                    if (names.Add(candidate))
                    {
                        return candidate;
                    }
                }
            }

            string name;
            do
            {
                name = nameof(Segment) + (number++).ToString(CultureInfo.InvariantCulture);
            }
            while (!names.Add(name));

            return name;
        }

        /// <summary>The sides after the polygon in the list, in one step with it and at its Z; none for a hidden polygon, whose stroke was not drawn either</summary>
        public void AddSides(XElement polygon, string lineName)
        {
            if ((string)polygon.Attribute("Visible") == "false")
            {
                return;
            }

            var vertices = polygon.Elements("Dependency").ToList();
            int count = vertices.Count;
            if (count < 2)
            {
                return;
            }

            double width = widthOf(lineName);
            var last = polygon;
            for (int i = 0; i < (count == 2 ? 1 : count); i++)
            {
                var from = vertices[i];
                var to = vertices[(i + 1) % count];
                string fromKey = Key(from);
                string toKey = Key(to);
                if (fromKey == toKey)
                {
                    continue;
                }

                var existing = drawn.FirstOrDefault(side => side.Ends.Contains(fromKey) && side.Ends.Contains(toKey)).Segment;
                if (existing != null)
                {
                    double existingWidth = widthOf((string)existing.Attribute("Style") ?? StyleManager.LineStyleName);
                    if (made.Contains(existing) ? width >= existingWidth : width > existingWidth)
                    {
                        SetLine(existing, lineName);
                    }

                    continue;
                }

                var side = new XElement(nameof(Segment), new XAttribute("Name", NameOf(from, to)));
                SetLine(side, lineName);
                side.SetAttributeValue("Z", (string)polygon.Attribute("Z"));
                side.SetAttributeValue("Step", StepRole.GroupWithPrevious.ToString());
                side.Add(new XElement(from), new XElement(to));
                last.AddAfterSelf(side);
                last = side;
                drawn.Add(([fromKey, toKey], side));
                made.Add(side);
            }
        }
    }

    /// <summary>The alpha of a color as a file writes it; 255 for none (the default draws) and for a name</summary>
    static int Alpha(string color)
    {
        return string.IsNullOrEmpty(color) ? 255 : color.ToColor().A;
    }

    static double? TryReadDouble(string text)
    {
        return double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out double value) ? value : null;
    }
}
