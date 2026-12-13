// Port of Main/Avalonia/LiveGeometry/Styles/StyleManager.cs: the styles of a drawing,
// the defaults a new drawing starts with (which a file names without carrying), and the
// default style of each kind of figure. Left out: creating, renaming and deleting styles
// (the editor's), the picker's IsOffered.

class StyleManager {
    // The names of the default styles: a figure whose style is the default of its kind is
    // written without one, and a file names a default it doesn't carry
    static FreePointStyleName = "FreePoint";
    static PointOnFigureStyleName = "PointOnFigure";
    static IntersectionPointStyleName = "IntersectionPoint";
    static MidpointStyleName = "Midpoint";
    static DependentPointStyleName = "DependentPoint";
    static LineStyleName = "Line";
    static SliderTrackStyleName = "SliderTrack";
    static CoincidentLineStyleName = "CoincidentLine";
    static HandleStyleName = "Handle";
    static ShapeStyleName = "Shape";
    static GreenShapeStyleName = "GreenShape";
    static TextStyleName = "Text";
    static HeadingStyleName = "Heading";
    static ExplanationStyleName = "Explanation";
    static GalleryLocusStyleName = "GalleryLocus";

    /** What files from before 2026-09-29 call the dependent point style */
    static LegacyDependentPointStyleName = "DependentPointStyle";

    static ThinStrokeWidth = 1.5;
    static ThickStrokeWidth = 2.5;

    /** The kinds of style a file may hold, by element name */
    static StyleTypes = [LineStyle, FillStyle, PointStyle, TextStyle];

    constructor(drawing) {
        this.list = [];
        this.aliases = new Map();
        this.numDefaultStyles = 0;
        this.addDefaultStyles();
        this.drawing = drawing;
    }

    onStyleAdded(style) {
        if (style.name === "") {
            style.name = this.generateUniqueName();
        }

        style.styleManager = this;
    }

    generateUniqueName() {
        let n = 1;
        while (this.get(String(n)) != null) {
            n++;
        }

        return String(n);
    }

    /** The style of that name (the indexer); null when there is none */
    get(name) {
        name = StyleManager.canonicalName(name);
        const target = this.aliases.get(name);
        if (target != null) {
            name = target;
        }

        for (const style of this.list) {
            if (style.name === name) {
                return style;
            }
        }

        return null;
    }

    /** The name a style goes by now, for the names older files use */
    static canonicalName(name) {
        return name === StyleManager.LegacyDependentPointStyleName ? StyleManager.DependentPointStyleName : name;
    }

    getAllStyles() {
        return this.list;
    }

    /**
     * The styles of a new drawing. Their colors are the theme's (the paper group of
     * AppTheme): the base value from the Light theme, an override from every other.
     */
    addDefaultStyles() {
        const freePointStyle = StyleManager.themedPoint(StyleManager.FreePointStyleName, 10, theme => theme.freePointFill);
        const pointOnFigureStyle = StyleManager.themedPoint(StyleManager.PointOnFigureStyleName, 10, theme => theme.pointOnFigureFill);
        const intersectionPointStyle = StyleManager.themedPoint(StyleManager.IntersectionPointStyleName, 8, theme => theme.intersectionPointFill);
        const midpointStyle = StyleManager.themedPoint(StyleManager.MidpointStyleName, 8, theme => theme.midpointFill);
        const dependentPointStyle = StyleManager.themedPoint(StyleManager.DependentPointStyleName, 8, theme => theme.dependentPointFill);
        const pointStyles = [
            dependentPointStyle,
            StyleManager.huePoint("RedPoint", "#FF7B7B", "#F07272"),
            midpointStyle,
            freePointStyle,
            pointOnFigureStyle,
            intersectionPointStyle,
            StyleManager.huePoint("BluePoint", "#7EA8F8", "#6E9EF5"),
            StyleManager.huePoint("PurplePoint", "#B98CF5", "#A77EF0")
        ];
        pointStyles.push(...StyleHue.All.map(StyleManager.bead));

        // the handles of a Bezier path: small gray squares
        const handleStyle = StyleManager.themedPoint(StyleManager.HandleStyleName, 7, theme => theme.dependentPointFill);
        handleStyle.shape = PointShape.Square;
        pointStyles.push(handleStyle);

        // Lines: thin, thick, and dashed. Gray is the theme's: the line every new figure gets
        const lineStyle = new LineStyle();
        lineStyle.name = StyleManager.LineStyleName;
        lineStyle.bindToTheme("color", theme => theme.line);
        const thickLineStyle = new LineStyle();
        thickLineStyle.name = "ThickLine";
        thickLineStyle.strokeWidth = StyleManager.ThickStrokeWidth;
        thickLineStyle.bindToTheme("color", theme => AppTheme.withAlpha(theme.ink, 230));
        const dashedLineStyle = StyleManager.hueLine("DashedLine", StyleHue.Gray, 1.25, LineDash.Dash);
        const lineStyles = [lineStyle];
        lineStyles.push(...StyleHue.Colors.map(hue => StyleManager.hueLine(hue.name + "Line", hue, StyleManager.ThinStrokeWidth, LineDash.Solid)));
        lineStyles.push(thickLineStyle);
        lineStyles.push(...StyleHue.Colors.map(hue => StyleManager.hueLine("Thick" + hue.name + "Line", hue, StyleManager.ThickStrokeWidth, LineDash.Solid)));
        lineStyles.push(dashedLineStyle);
        lineStyles.push(...StyleHue.Colors.map(hue => StyleManager.hueLine("Dashed" + hue.name + "Line", hue, StyleManager.ThinStrokeWidth, LineDash.Dash)));
        lineStyles.push(...StyleManager.grayLines());

        // a bar rather than a line: what the knob of a slider runs along
        const sliderTrackStyle = new LineStyle();
        sliderTrackStyle.name = StyleManager.SliderTrackStyleName;
        sliderTrackStyle.strokeWidth = 6;
        sliderTrackStyle.bindToTheme("color", theme => theme.sliderTrack);
        lineStyles.push(sliderTrackStyle);

        // a line drawn over another as it is built (an arc on its circle): wider and faint,
        // so that it shows through and every one more deepens the color
        const coincidentLineStyle = new LineStyle();
        coincidentLineStyle.name = StyleManager.CoincidentLineStyleName;
        coincidentLineStyle.color = Color.fromArgb(0x4F, 0x00, 0xBA, 0xD7);
        coincidentLineStyle.strokeWidth = 4;
        lineStyles.push(coincidentLineStyle);

        // Fills: a flat one and a gradient per hue, and the two that were always there, the
        // yellow of a new polygon (the theme's) and the classic green
        const shapeStyle = new FillStyle();
        shapeStyle.name = StyleManager.ShapeStyleName;
        shapeStyle.bindToTheme("fill", theme => new SolidColorBrush(theme.shapeFill));
        const greenShapeStyle = new FillStyle();
        greenShapeStyle.name = StyleManager.GreenShapeStyleName;
        greenShapeStyle.fill = new SolidColorBrush(Color.fromArgb(100, 200, 255, 200));
        greenShapeStyle.setOverride(AppTheme.Dark.name, "fill", new SolidColorBrush(Color.fromArgb(100, 128, 200, 128)));
        const shapeStyles = [];
        shapeStyles.push(...StyleHue.All.map(hue => StyleManager.hueFill(hue.name + "Fill", hue, false)));
        shapeStyles.push(...StyleHue.All.map(hue => StyleManager.hueFill(hue.name + "Gradient", hue, true)));
        shapeStyles.push(shapeStyle);
        shapeStyles.push(greenShapeStyle);

        // Text: labels and notes. Heading and Explanation: a drawing's caption (a heading in
        // the splash's blue, the explanation in the chrome's text color). The locus of a
        // gallery drawing's "drag to here" ring.
        const textStyle = StyleManager.themedText(StyleManager.TextStyleName, 18);
        const headingStyle = new TextStyle();
        headingStyle.name = StyleManager.HeadingStyleName;
        headingStyle.fontSize = 30;
        headingStyle.color = Color.fromRgb(0x1F, 0x4E, 0x8C);
        headingStyle.fontFamily = "Segoe UI";
        headingStyle.bold = true;
        headingStyle.setOverride(AppTheme.Dark.name, "color", Color.fromRgb(0x9C, 0xC4, 0xF0));
        const explanationStyle = new TextStyle();
        explanationStyle.name = StyleManager.ExplanationStyleName;
        explanationStyle.fontSize = 16;
        explanationStyle.fontFamily = "Segoe UI";
        explanationStyle.bindToTheme("color", theme => theme.text);
        const galleryLocusStyle = new LineStyle();
        galleryLocusStyle.name = StyleManager.GalleryLocusStyleName;
        galleryLocusStyle.color = Color.fromRgb(0xE0, 0x36, 0x2B);
        galleryLocusStyle.strokeWidth = 2.5;

        const newStyles = [
            ...pointStyles,
            ...lineStyles,
            ...shapeStyles,
            textStyle,
            headingStyle,
            explanationStyle,
            galleryLocusStyle
        ];
        for (const style of newStyles) {
            this.add(style);
        }

        this.numDefaultStyles = newStyles.length;
    }

    /** A point style filled with a theme color, rimmed with the theme's ink */
    static themedPoint(name, size, fill) {
        const style = new PointStyle();
        style.name = name;
        style.size = size;
        style.bindToTheme("fill", theme => new SolidColorBrush(fill(theme)));
        style.bindToTheme("color", theme => AppTheme.withAlpha(theme.ink, 100));
        return style;
    }

    /** A point style of a color of its own on each paper, rimmed with the theme's ink, as small as the constructed ones */
    static huePoint(name, fill, darkFill) {
        const style = new PointStyle();
        style.name = name;
        style.size = 8;
        style.fill = new SolidColorBrush(Color.parse(fill));
        style.setOverride(AppTheme.Dark.name, "fill", new SolidColorBrush(Color.parse(darkFill)));
        style.bindToTheme("color", theme => AppTheme.withAlpha(theme.ink, 100));
        return style;
    }

    /** A big point with a highlight, for the points that matter */
    static bead(hue) {
        const style = new PointStyle();
        style.name = hue.name + "Bead";
        style.size = 12;
        style.fill = hue.beadFill;
        style.color = hue.beadRim;
        style.setOverride(AppTheme.Dark.name, "fill", hue.darkBeadFill);
        style.setOverride(AppTheme.Dark.name, "color", hue.darkBeadRim);
        return style;
    }

    static hueLine(name, hue, strokeWidth, dash) {
        const style = new LineStyle();
        style.name = name;
        style.color = hue.stroke;
        style.strokeWidth = strokeWidth;
        style.dash = dash;
        style.setOverride(AppTheme.Dark.name, "color", hue.darkStroke);
        return style;
    }

    /** The gray row of the line picker: a helper construction stepped back without being hidden (the app's GrayLines) */
    static grayLines() {
        const gray = StyleHue.Gray;
        return [
            StyleManager.grayLine("FaintLine", Color.parse("#1A000000"), Color.parse("#474747")),
            StyleManager.grayLine("LightLine", Color.parse("#33000000"), Color.parse("#5C5C5C")),
            StyleManager.grayLine("InkLine", Color.parse("#FF000000"), Color.parse("#F2F2F2")),
            StyleManager.grayLine("FaintDashedLine", Color.parse("#40000000"), Color.parse("#6A6A6A"), LineDash.Dash, 1.25),
            StyleManager.grayLine("DottedLine", gray.stroke, gray.darkStroke, LineDash.Dot, 1.25),
            StyleManager.grayLine("DashDotLine", gray.stroke, gray.darkStroke, LineDash.DashDot, 1.25),
            StyleManager.grayLine("DashDotDotLine", gray.stroke, gray.darkStroke, LineDash.DashDotDot, 1.25),
            StyleManager.grayLine("SoftLine", Color.parse("#32000000"), Color.parse("#505050"), LineDash.Solid, 3)
        ];
    }

    static grayLine(name, color, darkColor, dash = LineDash.Solid, strokeWidth = StyleManager.ThinStrokeWidth) {
        const style = new LineStyle();
        style.name = name;
        style.color = color;
        style.strokeWidth = strokeWidth;
        style.dash = dash;
        style.setOverride(AppTheme.Dark.name, "color", darkColor);
        return style;
    }

    /** The hue's gradient, or its lighter end alone */
    static hueFill(name, hue, gradient) {
        const style = new FillStyle();
        style.name = name;
        style.fill = gradient ? hue.fill : hue.solidFill;
        style.setOverride(AppTheme.Dark.name, "fill", gradient ? hue.darkFill : hue.darkSolidFill);
        return style;
    }

    /** The thin line of the hue: the default line for gray (LineStyleNameOf) */
    static lineStyleNameOf(hue) {
        return hue === StyleHue.Gray ? StyleManager.LineStyleName : hue.name + "Line";
    }

    /**
     * What a default shape style of a file from before 2026-12-13 is now: the line of its
     * outline (null for one without) and its fill; null for any other name
     * (StyleManager.LegacyShapeNames)
     */
    static legacyShapeNames(styleName) {
        if (styleName === "OutlinedShape") {
            return { line: StyleManager.LineStyleName, fill: StyleHue.Gray.name + "Fill" };
        }

        for (const hue of StyleHue.All) {
            if (styleName === hue.name + "Outline") {
                return { line: StyleManager.lineStyleNameOf(hue), fill: hue.name + "Fill" };
            }

            if (styleName === "Gradient" + hue.name + "Outline") {
                return { line: StyleManager.lineStyleNameOf(hue), fill: hue.name + "Gradient" };
            }

            if (styleName === hue.name + "Shape" && styleName !== StyleManager.GreenShapeStyleName) {
                return { line: null, fill: hue.name + "Gradient" };
            }
        }

        return null;
    }

    static newDrawingDefaults = null;

    /** The default style of that name as a new drawing has it, or null; only to look at (GetNewDrawingDefault) */
    static getNewDrawingDefault(name) {
        if (StyleManager.newDrawingDefaults == null) {
            StyleManager.newDrawingDefaults = new Map(StyleManager.createDefaultStyles().map(style => [style.name, style]));
        }

        return StyleManager.newDrawingDefaults.get(name) ?? null;
    }

    /** A text style in the theme's ink */
    static themedText(name, fontSize) {
        const style = new TextStyle();
        style.name = name;
        style.fontSize = fontSize;
        style.fontFamily = "Segoe UI";
        style.bindToTheme("color", theme => theme.ink);
        return style;
    }

    getStyle(name) {
        return this.get(name);
    }

    /**
     * The style a new figure gets: points go by their kind, a slider gets its track's;
     * everything else the first style of the default name that fits (GetDefaultStyle)
     */
    assignDefaultStyle(figure) {
        const byKind = figure.isPoint === true ? this.getStyle(StyleManager.getDefaultPointStyleName(figure))
            : figure.isSlider === true ? this.getStyle(StyleManager.SliderTrackStyleName)
                : null;
        if (byKind != null && byKind.constructor.supportsFigure(figure)) {
            return byKind;
        }

        return this.getDefaultStyle(StyleManager.styledFigure(figure));
    }

    /** The figure whose styles the figure takes: itself, but for a Bezier path, whose style is its inside's */
    static styledFigure(figure) {
        return figure.isBezierPath === true && figure.interior != null ? figure.interior : figure;
    }

    /** The default line for a figure that has an outline of its own (a segment, a circle, a sector), the default fill for a polygon, whose outline is its side segments, else the first style that fits */
    getDefaultStyle(figure) {
        const supportedStyles = this.getSupportedStyles(figure);

        // the area under a graph: outlined in green, a gradient inside (getDefaultFillStyle)
        if (figure.isGraphArea === true) {
            const green = supportedStyles.find(style => style.name === "GreenLine");
            if (green != null) {
                return green;
            }
        }

        return supportedStyles.find(style => style.name === StyleManager.LineStyleName)
            ?? supportedStyles.find(style => style.name === StyleManager.ShapeStyleName)
            ?? supportedStyles[0]
            ?? null;
    }

    /**
     * The fill a figure with an inside has until another is picked, whether it shows it or
     * not: the yellow of a polygon, but for a sector or a circular segment (gray, as its
     * outline is), the area under a graph (green) and a region (blue)
     */
    getDefaultFillStyle(figure) {
        const name = figure.isGraphArea === true ? "GreenGradient"
            : figure.isRegionFigure === true ? "BlueGradient"
                : figure.isArc === true && figure.isShapeWithInterior === true ? "GrayFill"
                    : StyleManager.ShapeStyleName;
        const isFill = style => style instanceof FillStyle;
        return [this.getStyle(name), this.getStyle(StyleManager.ShapeStyleName)].find(style => style != null && isFill(style))
            ?? this.list.find(isFill)
            ?? null;
    }

    getSupportedStyles(figure) {
        return this.list.filter(style => style.constructor.supportsFigure(figure));
    }

    static getDefaultPointStyleName(point) {
        if (point.isBezierPathHandle === true) {
            return StyleManager.HandleStyleName;
        }

        // PointOnFigure is a FreePoint, so it goes first; a point kept inside a shape is
        // draggable and tied to a figure like it, and takes the same green
        if (point instanceof PointOnFigure || point instanceof PointInRegion) {
            return StyleManager.PointOnFigureStyleName;
        }

        if (point instanceof FreePoint) {
            return StyleManager.FreePointStyleName;
        }

        if (point instanceof IntersectionPoint) {
            return StyleManager.IntersectionPointStyleName;
        }

        if (point instanceof MidPoint) {
            return StyleManager.MidpointStyleName;
        }

        // draggable along its circle or line, like a point on a figure
        if (point instanceof TranslatedPoint && point.hasFreedom) {
            return StyleManager.PointOnFigureStyleName;
        }

        return StyleManager.DependentPointStyleName;
    }

    clear() {
        this.list = [];
    }

    add(style) {
        this.list.push(style);
        this.onStyleAdded(style);
    }

    /** A fresh set of the styles a new drawing starts with, names included */
    static createDefaultStyles() {
        return new StyleManager(null).list;
    }

    /**
     * What the defaults looked like in files from before the named defaults (the phone and
     * CD drawings carry numbered copies): a file style that looks like one of these is taken
     * for the default it stands for, which follows the theme.
     */
    static legacyDefaults() {
        const legacyPoint = fill => {
            const style = new PointStyle();
            style.size = 10;
            style.fill = new SolidColorBrush(fill);
            style.color = Color.fromRgb(0, 0, 0);
            style.strokeWidth = 1;
            return style;
        };
        const legacyText = fontSize => {
            const style = new TextStyle();
            style.fontSize = fontSize;
            style.color = Color.fromRgb(0, 0, 0);
            style.fontFamily = "Segoe UI";
            return style;
        };
        return [
            [legacyPoint(Color.fromRgb(0xFF, 0xFF, 0x00)), StyleManager.FreePointStyleName],
            [legacyPoint(Color.fromRgb(0x00, 0xFF, 0x00)), StyleManager.PointOnFigureStyleName],
            [legacyPoint(Color.fromRgb(0xC0, 0xC0, 0xC0)), StyleManager.DependentPointStyleName],
            [legacyText(18), StyleManager.TextStyleName]
        ];
    }

    static legacySignatures = null;

    static getLegacySignatures() {
        if (StyleManager.legacySignatures == null) {
            StyleManager.legacySignatures = StyleManager.legacyDefaults()
                .map(([prototype, name]) => ({ type: prototype.constructor, signature: prototype.getBaseSignature(), name }));
        }

        return StyleManager.legacySignatures;
    }

    /** The name of the default the style looks like in Light, as one of the legacy defaults; null when none */
    static findLegacyDefault(style) {
        if (style.overrides.size !== 0 || style.saysThemes) {
            return null;
        }

        let signature = null;
        for (const legacy of StyleManager.getLegacySignatures()) {
            if (legacy.type !== style.constructor) {
                continue;
            }

            signature = signature ?? style.getBaseSignature();
            if (signature === legacy.signature) {
                return legacy.name;
            }
        }

        return null;
    }

    static looksLikeInLight(style, other) {
        return style.constructor === other.constructor
            && style.overrides.size === 0
            && !style.saysThemes
            && style.getBaseSignature() === other.getBaseSignature();
    }

    /**
     * A drawing's own styles (from a file, which carries only the ones its figures use)
     * completed with the default styles it lacks by name, in the order of a new drawing.
     * A file's copy of a default that looks the same in Light is dropped for the default
     * itself, which follows the theme. So is a copy under another name of what a default
     * used to look like (legacyDefaults): the figures find the default under the old name.
     */
    addWithDefaults(own) {
        const taken = new Set();
        this.aliases.clear();
        for (const style of own) {
            if (style.name === StyleManager.LegacyDependentPointStyleName) {
                style.name = StyleManager.DependentPointStyleName;
            }
        }

        for (const defaultStyle of StyleManager.createDefaultStyles()) {
            let replacement = own.find(s => s.name === defaultStyle.name) ?? null;
            if (replacement != null) {
                taken.add(replacement);
                if (StyleManager.looksLikeInLight(replacement, defaultStyle)) {
                    replacement = null;
                }
            }

            this.add(replacement ?? defaultStyle);
        }

        for (const style of own) {
            if (taken.has(style)) {
                continue;
            }

            const legacyName = StyleManager.findLegacyDefault(style);
            if (legacyName != null) {
                this.aliases.set(style.name, legacyName);
            } else {
                this.add(style);
            }
        }
    }
}
