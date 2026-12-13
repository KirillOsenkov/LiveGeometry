using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading.Tasks;
using System.Xml;
using System.Xml.Linq;
using Avalonia;
using Avalonia.Media.Imaging;

namespace LiveGeometry;

/// <summary>
/// "LiveGeometry.Desktop.exe --check &lt;folder&gt; &lt;output folder&gt;": opens every drawing under
/// the folder in the real editor, one after another, writes a PNG of each next to a report of
/// what went wrong (load errors, figures that don't exist) and exits. For triaging a pile of
/// old files without clicking through them.
/// </summary>
public partial class MainView
{
    public static string CheckFolder { get; set; }

    public static string CheckOutputFolder { get; set; }

    /// <summary>"--check ... --dark": the pictures under the dark theme instead of the light one</summary>
    public static bool CheckDark { get; set; }

    /// <summary>
    /// "--bench-expressions <file>": the expression strategies measured over the gallery
    /// (<see cref="ExpressionBenchmark"/>), the table written to the file; "console" for the
    /// browser's "/?bench=expressions", which has only the console
    /// </summary>
    public static string BenchmarkOutput { get; set; }

    async void RunExpressionBenchmark()
    {
        // after the first frame, as the other batch modes run: Environment.Exit from inside
        // the startup job never returned
        await Task.Delay(50);
        var lines = new List<string>();
        ExpressionBenchmark.Run(line =>
        {
            lines.Add(line);
            Console.WriteLine(line);
        });

        if (BenchmarkOutput != "console")
        {
            File.WriteAllLines(BenchmarkOutput, lines);
            Environment.Exit(0);
        }
    }

    public static string ModernizeFolder { get; set; }

    readonly List<string> checkMessages = new List<string>();

    async void RunCheck(string folder, string outputFolder)
    {
        Directory.CreateDirectory(outputFolder);
        DrawingHost.DrawingControl.DrawingAttach += drawing => drawing.Status += text =>
        {
            if (!string.IsNullOrEmpty(text) && !text.StartsWith("Processed in"))
            {
                checkMessages.Add(text);
            }
        };
        DrawingHost.UnhandledException += (s, e) => checkMessages.Add("EXCEPTION " + e.Exception.Message);
        MessageBox.Handler = text => checkMessages.Add("MESSAGE " + text);

        // written as it goes: a file that takes the process down is then the last one named
        var reportPath = Path.Combine(outputFolder, "report.txt");
        File.WriteAllText(reportPath, "");
        var report = new StringBuilder();

        // a single drawing instead of a folder of them: listing a file as a folder threw,
        // and the window stayed up with the error instead of exiting
        bool isSingleFile = File.Exists(folder);
        var files = isSingleFile
            ? [folder]
            : Directory.GetFiles(folder, "*.*", SearchOption.AllDirectories)
                .Where(f => f.EndsWith(".lgf", StringComparison.OrdinalIgnoreCase)
                    || f.EndsWith(".dgf", StringComparison.OrdinalIgnoreCase)
                    || f.EndsWith(".ggb", StringComparison.OrdinalIgnoreCase))
                .OrderBy(f => f)
                .ToArray();
        ShowEditor();

        // the pictures compare across runs and machines: the light theme unless asked for dark
        AppTheme.Apply(CheckDark ? AppTheme.Dark.Name : AppTheme.Light.Name);

        // as the gallery would show them: without the tools on a small screen
        ribbonChoice = !IsSmallScreen;
        UpdateRibbon();
        foreach (var file in files)
        {
            var relative = isSingleFile ? Path.GetFileName(file) : Path.GetRelativePath(folder, file);
            checkMessages.Clear();
            File.AppendAllText(reportPath, report.ToString());
            report.Clear();
            File.AppendAllText(reportPath, "=== " + relative + Environment.NewLine);
            try
            {
                OpenDrawing(Path.GetFileName(file), File.ReadAllBytes(file));
                await Task.Delay(50);
                var drawing = DrawingHost.CurrentDrawing;
                if (!GalleryDrawing.HasCaption(drawing))
                {
                    // a captioned drawing was laid out for the window on opening
                    drawing.CoordinateSystem.ZoomExtend();
                }
                await Task.Delay(120);

                var figures = drawing.Figures.Where(f => !(f is CartesianGrid)).ToArray();
                // the figures that fail on their own (their dependencies are fine): the
                // rest just inherit that
                var missing = figures
                    .Where(f => !f.Exists && f.Dependencies.All(d => d.Exists))
                    .Select(f => f.GetType().Name + " " + f.Name + Describe(f) + " <- " + string.Join(",", f.Dependencies.Select(d => d.Name)))
                    .ToArray();
                var counts = figures.GroupBy(f => f.GetType().Name).OrderByDescending(g => g.Count()).Select(g => g.Key + "x" + g.Count());
                report.AppendLine("  figures: " + figures.Length + " (" + string.Join(" ", counts) + ")");
                if (missing.Length > 0)
                {
                    report.AppendLine("  NOT EXISTING (" + figures.Count(f => !f.Exists) + " in all): " + string.Join("; ", missing));
                    report.AppendLine("  points: " + string.Join(" ", figures.OfType<IPoint>().Select(p =>
                        p.Name + (p.Exists ? "(" + p.Coordinates.X.ToString("0.##") + "," + p.Coordinates.Y.ToString("0.##") + ")" : "(-)"))));
                }

                foreach (var message in checkMessages)
                {
                    report.AppendLine("  " + message.Replace("\n", " | "));
                }

                // the steps as Step by Step would say them, for authoring them
                var steps = ConstructionSteps.Partition(drawing);
                for (int i = 0; i < steps.Count; i++)
                {
                    report.AppendLine("  step " + (i + 1) + " [" + string.Join(", ", steps[i].Figures.Select(f => f.Name)) + "]: " + steps[i].Text);
                }

                var control = DrawingHost.DrawingControl;
                var size = new PixelSize((int)control.Bounds.Width, (int)control.Bounds.Height);
                using var bitmap = new RenderTargetBitmap(size, new Avalonia.Vector(96, 96));
                bitmap.Render(control);
                var outputName = relative.Replace('\\', '_').Replace('/', '_');
                bitmap.Save(Path.Combine(outputFolder, outputName + ".png"), new PngBitmapEncoderOptions());

                // and the drawing in today's format: how a .dgf gets converted
                File.WriteAllText(Path.Combine(outputFolder, Path.ChangeExtension(outputName, ".lgf")), drawing.SaveAsText());
            }
            catch (Exception ex)
            {
                report.AppendLine("  CRASH " + ex.Message);
            }
        }

        File.AppendAllText(reportPath, report.ToString());
        Console.WriteLine("checked " + files.Length + " files");
        Environment.Exit(0);
    }

    /// <summary>
    /// "--modernize &lt;folder&gt;": writes into a file what loading it upgrades, so that the
    /// file itself is current. Two upgrades so far, each a one-off for the gallery: drawings
    /// marked IntersectionOrder="Legacy" get the swapped Algorithm attributes of the
    /// intersections the old circle/line order got wrong, and the mark dropped (2026-09-22);
    /// drawings before Version 1 get the offsets of their point labels and measurements in
    /// pixels - at the zoom this window shows the drawing at, which for a captioned drawing
    /// is the gallery's fit, so the labels stay exactly where they were on the desktop
    /// (2026-09-23; the window should be a landscape one) - and Version="1". Nothing else in
    /// the file changes. A third, for every folder of drawings (2026-12-13): a shape style
    /// becomes a line style and a fill style, and a polygon drawn with a stroke gets its
    /// side segments (<see cref="ModernizeShapeStyles"/>).
    /// </summary>
    async void RunModernize(string folder)
    {
        ShowEditor();

        // after the first frame: Environment.Exit from inside the startup job never returns,
        // and a folder whose files need no drawing opened got there without a wait
        await Task.Delay(50);
        int changedFiles = 0;
        foreach (var file in Directory.GetFiles(folder, "*.lgf"))
        {
            if (ModernizeShapeStyles(file))
            {
                Console.WriteLine(Path.GetFileName(file) + ": shape styles to line and fill styles");
                changedFiles++;
            }

            var document = XDocument.Load(file, LoadOptions.PreserveWhitespace);
            bool legacyOrder = (string)document.Root.Attribute("IntersectionOrder") == "Legacy";
            bool unitOffsets = document.Root.ReadDouble("Version") < 1;
            if (!legacyOrder && !unitOffsets)
            {
                continue;
            }

            OpenDrawing(Path.GetFileName(file), File.ReadAllBytes(file));
            await Task.Delay(50);
            var drawing = DrawingHost.CurrentDrawing;
            var figures = document.Root.Element("Figures");
            var changes = new List<string>();
            if (legacyOrder)
            {
                var byName = drawing.Figures.OfType<IntersectionPoint>().ToDictionary(p => p.Name);
                int swapped = 0;
                foreach (var element in figures.Elements("IntersectionPoint"))
                {
                    var point = byName[(string)element.Attribute("Name")];
                    if (point.AlgorithmName != (string)element.Attribute("Algorithm"))
                    {
                        element.SetAttributeValue("Algorithm", point.AlgorithmName);
                        swapped++;
                    }
                }

                document.Root.Attribute("IntersectionOrder").Remove();
                changes.Add(swapped + " intersections swapped");
            }

            if (unitOffsets)
            {
                double unitLength = drawing.CoordinateSystem.UnitLength;
                int converted = 0;
                foreach (var element in figures.Elements())
                {
                    if (drawing.Figures[(string)element.Attribute("Name")] is LabelWithOffset && element.Attribute("OffsetX") != null)
                    {
                        var x = element.ReadDouble("OffsetX") * unitLength;
                        var y = -element.ReadDouble("OffsetY") * unitLength;
                        element.SetAttributeValue("OffsetX", System.Math.Round(x, 1).ToStringInvariant());
                        element.SetAttributeValue("OffsetY", System.Math.Round(y, 1).ToStringInvariant());
                        converted++;
                    }
                }

                document.Root.SetAttributeValue("Version", "1");
                changes.Add(converted + " label offsets to pixels at " + unitLength.ToString("0.#") + " px/unit");
            }

            var settings = new XmlWriterSettings() { Indent = true, Encoding = new UTF8Encoding(false), NewLineChars = "\r\n" };
            using (var writer = XmlWriter.Create(file, settings))
            {
                document.Save(writer);
            }

            Console.WriteLine(Path.GetFileName(file) + ": " + string.Join(", ", changes));
            changedFiles++;
        }

        Console.WriteLine("modernized " + changedFiles + " files");
        Environment.Exit(0);
    }

    /// <summary>
    /// The XML of a drawing from before 2026-12-13 as <see cref="LegacyShapeStyles"/> reads
    /// it, written back: the styles and the figures it changes and the sides it adds, and
    /// nothing else of the file - comments, the order of attributes and every number stay
    /// (a load and a save, <see cref="RunRewrite"/>, writes all of it anew). A style made of
    /// a shape style that no figure names then is left out, as a save leaves it out, unless
    /// it stands for a default by its name. The file is indented as the app writes it, with
    /// the line ends it had.
    /// </summary>
    public static bool ModernizeShapeStyles(string file)
    {
        string text = File.ReadAllText(file);
        var document = XDocument.Parse(text);
        string before = document.ToString();
        var made = LegacyShapeStyles.Upgrade(document.Root);
        if (document.ToString() == before)
        {
            return false;
        }

        var named = new HashSet<string>(document.Root
            .Descendants()
            .Attributes()
            .Where(attribute => attribute.Name == "Style" || attribute.Name == "Fill")
            .Select(attribute => attribute.Value));
        foreach (var style in document.Root.Element("Styles")?.Elements().ToList() ?? [])
        {
            string name = (string)style.Attribute("Name");
            if (made.Contains(name) && !named.Contains(name) && StyleManager.GetNewDrawingDefault(name) == null)
            {
                style.Remove();
            }
        }

        string lineEnd = text.Contains("\r\n") || !text.Contains('\n') ? "\r\n" : "\n";
        var settings = new XmlWriterSettings() { Indent = true, Encoding = new UTF8Encoding(false), NewLineChars = lineEnd };
        using (var stream = new MemoryStream())
        {
            using (var writer = XmlWriter.Create(stream, settings))
            {
                document.Save(writer);
            }

            string written = Encoding.UTF8.GetString(stream.ToArray());
            if (text.EndsWith("\n"))
            {
                written += lineEnd;
            }

            File.WriteAllText(file, written, new UTF8Encoding(false));
        }

        return true;
    }

    public static string RewriteFolder { get; set; }

    /// <summary>
    /// "--rewrite &lt;folder&gt;": every drawing loaded and saved again, so that the file is
    /// in today's format - what loading upgrades (default names, a figure's default name)
    /// and what saving leaves out (copies of the defaults, the style of a figure's kind,
    /// attributes at their defaults). The file's own viewport is kept: a captioned drawing
    /// is laid out for this window on opening, and its viewport is not what the file means.
    /// Neither is where that put the caption (<see cref="KeepCaptionLayout"/>).
    /// Made for the gallery (2026-09-29); harmless to rerun.
    /// </summary>
    async void RunRewrite(string folder)
    {
        ShowEditor();
        AppTheme.Apply(AppTheme.Light.Name);
        int changedFiles = 0;
        foreach (var file in Directory.GetFiles(folder, "*.lgf").OrderBy(f => f))
        {
            var before = File.ReadAllText(file);
            OpenDrawing(Path.GetFileName(file), File.ReadAllBytes(file));
            await Task.Delay(50);
            var drawing = DrawingHost.CurrentDrawing;
            if (RewriteGivesLetters)
            {
                GiveLetters(drawing, Path.GetFileName(file));
            }

            var rewritten = XDocument.Parse(drawing.SaveAsText());
            var original = XDocument.Parse(before);
            var viewport = rewritten.Root.Element("Viewport");
            var originalViewport = original.Root.Element("Viewport");
            if (viewport != null && originalViewport != null)
            {
                foreach (var side in new[] { "Left", "Top", "Right", "Bottom" })
                {
                    viewport.SetAttributeValue(side, (string)originalViewport.Attribute(side));
                }
            }

            KeepCaptionLayout(original, rewritten);

            // through a stream, so that the declaration says utf-8 (a StringBuilder makes it say utf-16)
            var settings = new XmlWriterSettings() { Indent = true, Encoding = new UTF8Encoding(false), NewLineChars = "\r\n" };
            string text;
            using (var stream = new MemoryStream())
            {
                using (var writer = XmlWriter.Create(stream, settings))
                {
                    rewritten.Save(writer);
                }

                text = Encoding.UTF8.GetString(stream.ToArray());
            }

            if (text != before)
            {
                File.WriteAllText(file, text, new UTF8Encoding(false));
                Console.WriteLine(Path.GetFileName(file) + ": rewritten");
                changedFiles++;
            }
        }

        Console.WriteLine("rewrote " + changedFiles + " files");
        Environment.Exit(0);
    }

    /// <summary>"--rewrite &lt;folder&gt; --letters": see <see cref="GiveLetters"/></summary>
    public static bool RewriteGivesLetters { get; set; }

    /// <summary>
    /// The figures named by their type and a number (Circle1, PerpendicularLine12), which is
    /// how drawings were named before lines and circles got letters (2026-10-04), take the
    /// letter a new drawing would give them, in the order of the list: circle c, line g.
    /// Through the Name setter, so that what names them follows (the dependencies a file
    /// lists by name, expressions). Points keep their names, and so do the figures still
    /// numbered by type (measurements, texts, angle marks). Prints each rename.
    /// </summary>
    static void GiveLetters(Drawing drawing, string fileName)
    {
        foreach (var figure in drawing.Figures.OfType<FigureBase>().ToArray())
        {
            var name = figure.Name;
            if (figure is IPoint
                || !figure.IsNamedWithLetters
                || !Regex.IsMatch(name ?? "", "^" + figure.GetType().Name + "[0-9]+$"))
            {
                continue;
            }

            figure.Name = "";
            Console.WriteLine(fileName + ": " + name + " -> " + figure.Name);
        }
    }

    static readonly string[] captionLayoutAttributes =["Pin", "OffsetX", "OffsetY", "WrapWidth", "Backdrop"];

    /// <summary>
    /// The caption's pin, offsets and width are those of the window the drawing was opened in
    /// (<see cref="GalleryDrawing.Fit"/> decides them again on every opening), and so are the
    /// offsets of the show/hide boxes pinned beside it: what the file had is kept, or a
    /// rewrite in a window of another size would change every drawing.
    /// </summary>
    static void KeepCaptionLayout(XDocument original, XDocument rewritten)
    {
        foreach (var name in new[] { GalleryDrawing.TitleName, GalleryDrawing.DescriptionName, GalleryDrawing.HintName })
        {
            KeepAttributes(FindFigure(original, "Label", name), FindFigure(rewritten, "Label", name));
        }

        var pinnedBoxes = original.Root.Element("Figures")?.Elements(nameof(ShowHideControl)).Where(e => e.Attribute("Pin") != null);
        foreach (var box in pinnedBoxes ?? [])
        {
            KeepAttributes(box, FindFigure(rewritten, nameof(ShowHideControl), (string)box.Attribute("Name")));
        }
    }

    static void KeepAttributes(XElement originalFigure, XElement rewrittenFigure)
    {
        if (originalFigure == null || rewrittenFigure == null)
        {
            return;
        }

        foreach (var attribute in captionLayoutAttributes)
        {
            var value = (string)originalFigure.Attribute(attribute);
            if (value != null)
            {
                rewrittenFigure.SetAttributeValue(attribute, value);
            }
        }
    }

    static XElement FindFigure(XDocument document, string elementName, string name)
    {
        return document.Root.Element("Figures")?.Elements(elementName).FirstOrDefault(e => (string)e.Attribute("Name") == name);
    }

    public static string SpaceLabelsFolder { get; set; }

    /// <summary>
    /// "--space-labels &lt;folder&gt;": a one-off (2026-09-23) that moved every point label
    /// that sat on its point out to the orbit rule's clearance (<see cref="PointLabel.SpaceFromPoint"/>),
    /// along its own direction from the point, and wrote the new offsets into the file.
    /// Nothing else in the file changes. Harmless to rerun.
    /// </summary>
    async void RunSpaceLabels(string folder)
    {
        ShowEditor();
        int changedFiles = 0;
        foreach (var file in Directory.GetFiles(folder, "*.lgf"))
        {
            var document = XDocument.Load(file, LoadOptions.PreserveWhitespace);
            var elements = document.Root.Element("Figures").Elements("PointLabel").ToArray();
            if (elements.Length == 0)
            {
                continue;
            }

            OpenDrawing(Path.GetFileName(file), File.ReadAllBytes(file));
            await Task.Delay(100);
            var drawing = DrawingHost.CurrentDrawing;
            int moved = 0;
            foreach (var element in elements)
            {
                var label = (PointLabel)drawing.Figures[(string)element.Attribute("Name")];
                var before = label.Offset;
                label.SpaceFromPoint();
                if (label.Offset.Minus(before).Length() > 0.5)
                {
                    element.SetAttributeValue("OffsetX", System.Math.Round(label.Offset.X, 1).ToStringInvariant());
                    element.SetAttributeValue("OffsetY", System.Math.Round(label.Offset.Y, 1).ToStringInvariant());
                    moved++;
                }
            }

            if (moved == 0)
            {
                continue;
            }

            var settings = new XmlWriterSettings() { Indent = true, Encoding = new UTF8Encoding(false), NewLineChars = "\r\n" };
            using (var writer = XmlWriter.Create(file, settings))
            {
                document.Save(writer);
            }

            Console.WriteLine(Path.GetFileName(file) + ": " + moved + " of " + elements.Length + " labels moved");
            changedFiles++;
        }

        Console.WriteLine("spaced labels in " + changedFiles + " files");
        Environment.Exit(0);
    }

    public static string RecaptionFolder { get; set; }

    // explanations whose single line breaks are meant: a numbered list, a formula on a line of its own
    static readonly HashSet<string> structuredCaptions = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
    {
        "BestFitCircle.lgf", "Ceva.lgf", "ParabolaGraph.lgf", "Pentagon.lgf", "Pythagoras.lgf", "SteinersProblem.lgf"
    };

    static readonly Regex formulaLine = new Regex(@"^(\d+\.\s|\[|\S+ = |\S+ \+ \S+ = )");

    /// <summary>
    /// "--recaption &lt;folder&gt;": a one-off that moved the gallery captions onto the screen
    /// (2026-09-23). The Title and Description labels of every drawing get the pin, offsets
    /// and column width that <see cref="GalleryDrawing.Fit"/> gives them in this window
    /// (which should be a landscape one), instead of X and Y, become clickable, and the
    /// explanations lose the line breaks that wrapped them by hand for a fixed width - the
    /// column wraps them now. Nothing else in the file changes.
    /// </summary>
    async void RunRecaption(string folder)
    {
        ShowEditor();
        int changedFiles = 0;
        foreach (var file in Directory.GetFiles(folder, "*.lgf"))
        {
            var document = XDocument.Load(file, LoadOptions.PreserveWhitespace);
            var labels = document.Root.Element("Figures").Elements("Label")
                .Where(e => (string)e.Attribute("Name") == GalleryDrawing.TitleName || (string)e.Attribute("Name") == GalleryDrawing.DescriptionName)
                .ToArray();
            if (labels.Length != 2)
            {
                continue;
            }

            var fileName = Path.GetFileName(file);
            var descriptionElement = labels.First(e => (string)e.Attribute("Name") == GalleryDrawing.DescriptionName);
            descriptionElement.SetAttributeValue("Text", Unwrap((string)descriptionElement.Attribute("Text"), structuredCaptions.Contains(fileName)));

            // laid out here, then written back
            using (var stream = new MemoryStream())
            {
                document.Save(stream);
                OpenDrawing(fileName, stream.ToArray());
            }

            await Task.Delay(50);
            var drawing = DrawingHost.CurrentDrawing;
            foreach (var element in labels)
            {
                var label = (Label)drawing.Figures[(string)element.Attribute("Name")];
                element.Attribute("X")?.Remove();
                element.Attribute("Y")?.Remove();

                // clickable again: a pinned label is dragged by its offset, which is how a
                // caption too long for a phone is pulled up to be read
                element.Attribute("IsHitTestVisible")?.Remove();
                element.SetAttributeValue("Pin", label.Pin.ToString());
                element.SetAttributeValue("OffsetX", label.PinOffset.X.ToStringInvariant());
                element.SetAttributeValue("OffsetY", label.PinOffset.Y.ToStringInvariant());
                element.SetAttributeValue("WrapWidth", label.WrapWidth.ToStringInvariant());
                element.SetAttributeValue("Backdrop", "true");
            }

            var settings = new XmlWriterSettings() { Indent = true, Encoding = new UTF8Encoding(false), NewLineChars = "\r\n" };
            using (var writer = XmlWriter.Create(file, settings))
            {
                document.Save(writer);
            }

            changedFiles++;
        }

        Console.WriteLine("recaptioned " + changedFiles + " files");
        Environment.Exit(0);
    }

    /// <summary>
    /// Joins the lines of a paragraph with spaces; a blank line still separates paragraphs.
    /// In a structured text a line after one ending with a colon, a numbered item and a
    /// formula (something = ...) stay on their own line.
    /// </summary>
    static string Unwrap(string text, bool structured)
    {
        var lines = text.Split([@"\n"], StringSplitOptions.None);
        var sb = new StringBuilder(lines[0]);
        for (int i = 1; i < lines.Length; i++)
        {
            var line = lines[i];
            var previous = lines[i - 1];
            bool hardBreak = line.Length == 0
                || previous.Length == 0
                || (structured && (previous.EndsWith(":") || formulaLine.IsMatch(line)));
            sb.Append(hardBreak ? @"\n" : " ");
            sb.Append(line);
        }

        return sb.ToString();
    }

    static string Describe(IFigure figure)
    {
        if (figure is PointByCoordinates point)
        {
            return " X=\"" + point.XExpression.Text + "\" Y=\"" + point.YExpression.Text + "\""
                + (point.XExpression.IsValid ? "" : " (X invalid)")
                + (point.YExpression.IsValid ? "" : " (Y invalid)");
        }

        return "";
    }
}
