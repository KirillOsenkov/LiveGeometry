using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Runtime.CompilerServices;
using System.Text.RegularExpressions;

namespace LiveGeometry;

/// <summary>
/// A drawing of the gallery: an .lgf file embedded in this assembly (Gallery/Drawings).
/// </summary>
public class GalleryItem
{
    public GalleryItem(string slug, string title, string fileName, double stackedFigureShare)
    {
        Slug = slug;
        Title = title;
        FileName = fileName;
        StackedFigureShare = stackedFigureShare;
    }

    /// <summary>
    /// With the caption under the figure (a phone in portrait), the figure keeps at least this
    /// share of the canvas's height, and what doesn't fit of the caption runs off the bottom
    /// (it is dragged up to be read). More than the usual third for a picture that is the
    /// point of the drawing.
    /// </summary>
    public double StackedFigureShare { get; }

    /// <summary>The name in the url: /gallery/morley</summary>
    public string Slug { get; }

    public string Title { get; }

    public string FileName { get; }

    public string Path => GalleryCatalog.PathPrefix + Slug;

    Avalonia.Rect? plane;
    bool isPlaneRead;

    /// <summary>See <see cref="GalleryDrawing.GetPlane(string)"/>; read once, it is asked on every resize of the window</summary>
    public Avalonia.Rect? Plane
    {
        get
        {
            if (!isPlaneRead)
            {
                plane = GalleryDrawing.GetPlane(LoadText());
                isPlaneRead = true;
            }

            return plane;
        }
    }

    /// <summary>Some of its points are characters (an emoji, a ★), drawn in the emoji font (<see cref="LiveGeometry.EmojiFont"/>)</summary>
    public bool UsesEmoji => LoadText().Contains(" Character=\"", StringComparison.Ordinal);

    string text;

    public string LoadText()
    {
        if (text == null)
        {
            var assembly = typeof(GalleryItem).Assembly;
            using var stream = assembly.GetManifestResourceStream("LiveGeometry.Gallery.Drawings." + FileName);
            using var reader = new StreamReader(stream);
            text = reader.ReadToEnd();
        }

        return text;
    }
}

/// <summary>
/// The drawings of the gallery, in the order of the tour (previous / next).
/// </summary>
public static class GalleryCatalog
{
    public const string PathPrefix = "/gallery/";

    public static IReadOnlyList<GalleryItem> Items { get; } = new[]
    {
        Item("stretchy-slime", "Stretchy Slime", stackedFigureShare: 0.5),
        Item("continuous-deformations", "Continuous Deformations"),
        Item("magic-tree", "Magic Tree", stackedFigureShare: 0.5),
        Item("bubbles", "Bubbles"),
        Item("treasure-island", "Treasure Island", stackedFigureShare: 0.5),
        Item("pythagoras", "Pythagorean Theorem"),
        Item("circumscribed-circle", "Circumscribed Circle"),
        Item("moon-jelly", "Moon Jelly", stackedFigureShare: 0.5),
        Item("aperiodic-monotile", "Aperiodic Monotile"),
        Item("inscribed-circle", "Inscribed Circle"),
        Item("circle-touching-three-lines", "Circle Touching Three Lines"),
        Item("morley", "Morley's Miracle"),
        Item("connect-the-dots", "Connect the Dots", stackedFigureShare: 0.55),
        Item("castle", "Castle"),
        Item("squares-around-rhombus", "Squares Around a Rhombus"),
        Item("fibonacci-spiral", "Fibonacci Spiral"),
        Item("square-between-squares", "Square Between Squares"),
        Item("seventeen-squares", "Seventeen Squares"),
        Item("van-aubels-theorem", "Van Aubel's Theorem"),
        Item("bezier", "Bézier Curve"),
        Item("design-a-font", "Design a Font", stackedFigureShare: 0.55),
        Item("triangle-on-3-lines", "Triangle on Three Lines", "TriangleOn3Lines"),
        Item("light-it-with-the-sun", "Light It with the Sun", "BurningGlass"),
        Item("simson-line", "Simson Line"),
        Item("steiners-problem", "Steiner's Problem", stackedFigureShare: 0.5),
        Item("pentagon", "Regular Pentagon", stackedFigureShare: 0.5),
        Item("catenary", "Catenary"),
        Item("carpenters-square", "Carpenter's Square"),
        Item("circle-inversion", "Inversion in a Circle"),
        Item("hat-kites", "Eight Kites Make a Hat"),
        Item("hat-family", "The Hat Family"),
        Item("arc-plus-arc", "Arc Plus Arc"),
        Item("angles-in-a-circle", "Inscribed Angle"),
        Item("fireworks", "Fireworks", stackedFigureShare: 0.5),
        Item("circle-tangents", "Tangents to a Circle"),
        Item("splitting-triangle", "Midsegments of a Triangle"),
        Item("poke-the-blob", "Poke the Blob", stackedFigureShare: 0.5),
        Item("parabola", "Parabola"),
        Item("ellipse-from-circle", "Ellipse from a Circle"),
        Item("wireframe-cube", "Wireframe Cube"),
        Item("sine-wave", "Sine Wave"),
        Item("spiral", "Spiral"),
        Item("pappus", "Pappus's Theorem"),
        Item("trapezoid", "A Trapezoid Surprise"),
        Item("quadrilateral-midpoints", "Varignon's Theorem"),
        Item("falling-ladder", "The Falling Ladder", "Ladder"),
        Item("square-in-square", "Square in a Square"),
        Item("composition-of-reflections", "Two Reflections"),
        Item("sierpinski", "Sierpinski Triangle"),
        Item("napoleons-theorem", "Napoleon's Theorem"),
        Item("golden-angle", "Golden Angle", stackedFigureShare: 0.55),
        Item("platonic-solids", "The Five Platonic Solids", "PlatonicSolids"),
        Item("parabola-graph", "Graph of a Parabola"),
        Item("reuleaux-triangle", "Reuleaux Triangle"),
        Item("cavalieri-principle", "Cavalieri's Principle"),
        Item("rose", "A Rose"),
        Item("picks-theorem", "Pick's Theorem", "PickTheorem"),
        Item("kaleidoscope", "Kaleidoscope", stackedFigureShare: 0.55),
        Item("desargues", "Desargues' Theorem"),
        Item("ellipse-evolute", "Ellipse and Its Evolute"),
        Item("pump-up-the-balloon", "Pump Up the Balloon", stackedFigureShare: 0.5),
        Item("line-of-best-fit", "Line of Best Fit"),
        Item("measuring-distance", "Measuring Across a Lake", stackedFigureShare: 0.5),
        Item("complex-numbers", "Complex Multiplication"),
        Item("shaded-squares", "Shaded Squares"),
        Item("ceva", "Ceva's Theorem"),
        Item("conic-through-five-points", "Conic Through Five Points"),
        Item("tessellation", "Make Your Own Tessellation", stackedFigureShare: 0.5),
        Item("times-tables", "Times Tables on a Circle", stackedFigureShare: 0.5),
        Item("spirograph", "Spirograph", stackedFigureShare: 0.5),
        Item("cycloid", "Cycloid", stackedFigureShare: 0.29),
        Item("gears", "Gears", stackedFigureShare: 0.5),
        Item("snowflake", "Design a Snowflake", stackedFigureShare: 0.5),
        Item("tangram", "Tangram", stackedFigureShare: 0.5),
        Item("chase-the-rainbow", "Chase the Rainbow", stackedFigureShare: 0.55),
        Item("flower-of-life", "Flower of Life", stackedFigureShare: 0.5),
        Item("optical-illusions", "Don't Trust Your Eyes", stackedFigureShare: 0.5),
        Item("arbelos", "The Shoemaker's Knife"),
        Item("straight-line-from-circles", "A Straight Line from Circles", "Peaucellier"),
        Item("pins-and-string", "Two Pins and a String"),
        Item("billiards", "Billiards", stackedFigureShare: 0.5),
        Item("fold-the-cube", "Fold the Cube"),
        Item("spiral-of-theodorus", "Spiral of Theodorus", stackedFigureShare: 0.5),
        Item("clock-hands", "Clock Hands"),
        Item("make-a-rainbow", "Make a Rainbow", "Prism", stackedFigureShare: 0.45),
        Item("perspective", "Three-Point Perspective"),
        Item("inside-a-raindrop", "Inside a Raindrop", "Raindrop", stackedFigureShare: 0.5),
        Item("what-is-pi", "What Is π?"),
        Item("slice-the-pizza", "Slice the Pizza", stackedFigureShare: 0.5),
        Item("honeycomb-facts", "Honeycomb Facts", stackedFigureShare: 0.5),
        Item("lunes-of-hippocrates", "Two Moons and a Triangle"),
        Item("upside-down-candle", "The Upside-Down Candle"),
        Item("yin-yang", "Yin and Yang"),
        Item("grazing-goat", "The Grazing Goat"),
        Item("ring-and-stick", "The Ring and the Stick"),
        Item("salinon", "The Salt Cellar"),
        Item("twin-circles", "Archimedes' Twin Circles"),
        Item("spin-the-die", "Spin the Die", stackedFigureShare: 0.5),
        Item("counting-overlaps", "Counting Overlaps"),
        Item("pizza-theorem", "The Pizza Theorem"),
        Item("square-around-four-points", "Square Around Four Points"),
        Item("haberdashers-puzzle", "The Haberdasher's Puzzle", stackedFigureShare: 0.5),
        Item("triangle-to-square", "Triangle to Square in Five Pieces", stackedFigureShare: 0.5),
        Item("square-in-triangle", "Inscribed Square in a Triangle", stackedFigureShare: 0.5),
        Item("circle-in-the-corner", "Fit a Circle in the Corner"),
        Item("circle-touching-three-circles", "Circle Touching Three Circles", stackedFigureShare: 0.5),
        Item("wider-but-thinner", "Wider but Thinner", stackedFigureShare: 0.5),
        Item("four-thirds-of-a-triangle", "Four Thirds of a Triangle", stackedFigureShare: 0.5),
        Item("above-and-below", "Above and Below", stackedFigureShare: 0.5),
    };

    /// <summary>
    /// Rewrites the Items block of this source file in the given order, for the gallery's
    /// arrange mode: every drawing keeps its own line, comments and blank lines between them
    /// go. Returns the path written. Desktop only: it needs the source tree.
    /// </summary>
    public static string SaveOrder(IEnumerable<GalleryItem> order)
    {
        var sourcePath = SourcePath();
        var text = File.ReadAllText(sourcePath);
        var lines = text.Split(["\r\n", "\n"], StringSplitOptions.None).ToList();
        int start = lines.FindIndex(line => line.Contains("Items { get; } = new[]")) + 2;
        int end = lines.FindIndex(start, line => line.Trim() == "};");
        var itemLines = lines
            .Skip(start)
            .Take(end - start)
            .Select(line => (line, match: Regex.Match(line, "Item\\(\"([^\"]+)\"")))
            .Where(pair => pair.match.Success)
            .ToDictionary(pair => pair.match.Groups[1].Value, pair => pair.line);
        var block = order.Select(item => itemLines[item.Slug]).ToList();
        lines.RemoveRange(start, end - start);
        lines.InsertRange(start, block);
        File.WriteAllText(sourcePath, string.Join("\r\n", lines));
        return sourcePath;
    }

    // this file: the attribute names the file of the call, which is why it is called from here
    static string SourcePath([CallerFilePath] string path = null)
    {
        return path;
    }

    /// <param name="fileName">Without extension; by default the slug in PascalCase</param>
    /// <param name="stackedFigureShare">See <see cref="GalleryItem.StackedFigureShare"/></param>
    static GalleryItem Item(
        string slug,
        string title,
        string fileName = null,
        double stackedFigureShare = GalleryDrawing.StackedFigureShare)
    {
        fileName ??= string.Concat(slug.Split('-').Select(word => char.ToUpperInvariant(word[0]) + word.Substring(1)));
        return new GalleryItem(slug, title, fileName + ".lgf", stackedFigureShare);
    }

    public static GalleryItem FindBySlug(string slug)
    {
        return Items.FirstOrDefault(item => string.Equals(item.Slug, slug, StringComparison.OrdinalIgnoreCase));
    }

    /// <summary>The drawing a path like /gallery/morley names, or null</summary>
    public static GalleryItem FindByPath(string path)
    {
        if (path == null || !path.StartsWith(PathPrefix, StringComparison.OrdinalIgnoreCase))
        {
            return null;
        }

        return FindBySlug(path.Substring(PathPrefix.Length).Trim('/'));
    }

    public static int IndexOf(GalleryItem item)
    {
        for (int i = 0; i < Items.Count; i++)
        {
            if (Items[i] == item)
            {
                return i;
            }
        }

        return -1;
    }
}
