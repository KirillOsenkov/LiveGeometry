// Port of Main/Avalonia/LiveGeometry/Serialization/LegacyShapeStyles.cs: brings the XML of
// a drawing from before 2026-12-13 up to date before it is read. Until then a shape had
// one style for its outline and its inside (ShapeStyle), and a polygon drew its outline
// itself. Now the outline is a line style and the inside a fill style, and a polygon's
// outline is the segments along its sides. So, in the XML: every ShapeStyle becomes a
// LineStyle (where its stroke draws something) and a FillStyle (where it fills); a figure
// that named it, or one of the default shape styles of then (StyleManager.legacyShapeNames),
// names the two and says Filled and Outlined where its kind isn't so by itself; and a
// polygon drawn with a stroke gets a segment in that line along every side that has none.
// A file in the new format is left as it is.

const LegacyShapeStyles = {
    LineProperties: ["Color", "StrokeWidth", "Dash"],
    FillProperties: ["Fill", "Texture"],

    /** The root of a drawing (with Styles and Figures) */
    upgrade(root) {
        const figures = Xml.element(root, "Figures") ?? root;
        const styles = Xml.element(root, "Styles");
        const looks = new Map();
        if (styles != null) {
            LegacyShapeStyles.splitStyles(styles, looks);
        }

        const ownStyles = new Map();
        for (const style of styles != null ? Xml.elements(styles) : []) {
            const name = style.getAttribute("Name");
            if (name != null) {
                ownStyles.set(name, style.localName);
            }
        }

        const lookOf = name => looks.get(name) ?? (ownStyles.has(name) ? null : StyleManager.legacyShapeNames(name));
        const isFill = name => ownStyles.has(name)
            ? ownStyles.get(name) === "FillStyle"
            : StyleManager.getNewDrawingDefault(name) instanceof FillStyle;

        // how wide the line of that name is drawn, 0 for one that draws nothing: the
        // file's own style, else the default of the name
        const widthOf = name => {
            const own = styles != null ? Xml.elements(styles).find(style => style.getAttribute("Name") === name) : null;
            if (own != null) {
                if (LegacyShapeStyles.alpha(own.getAttribute("Color")) === 0) {
                    return 0;
                }

                const width = own.getAttribute("StrokeWidth");
                return width != null && LegacyShapeStyles.isNumber(width) ? Number(width) : 1;
            }

            const defaultStyle = StyleManager.getNewDrawingDefault(name);
            return defaultStyle instanceof LineStyle ? defaultStyle.strokeWidth : 1;
        };
        const sides = LegacyShapeStyles.sideMaker(figures, widthOf);

        for (const figure of Xml.elements(figures)) {
            const type = FigureTypes.find(figure.localName);
            if (type == null) {
                continue;
            }

            LegacyShapeStyles.upgradeBelow(figure, lookOf);

            // a figure without a style had the default of its kind, which was a shape
            // style for some kinds: where the file has its own under that name, that one
            const kind = type.prototype;
            let styleName = figure.getAttribute("Style");
            const oldDefault = LegacyShapeStyles.oldDefaultOf(kind);
            if (styleName == null && oldDefault != null && looks.has(oldDefault)) {
                styleName = oldDefault;
            }

            if (styleName == null) {
                continue;
            }

            const look = lookOf(styleName);
            if (kind instanceof PolygonBase) {
                // a polygon says its Fill now, never a Style: this one is from before. A
                // line style was its outline alone.
                const line = look != null ? look.line : isFill(styleName) ? null : styleName;
                const fill = look != null ? look.fill : isFill(styleName) ? styleName : null;
                figure.removeAttribute("Style");
                if (fill != null) {
                    figure.setAttribute("Fill", fill);
                } else {
                    figure.setAttribute("Filled", "false");
                }

                if (line != null) {
                    sides.addSides(figure, line);
                }
            } else if (kind.isBezierPath === true) {
                // the path's style was its inside's; its outline is its sides, as it was
                const fill = look != null ? look.fill : isFill(styleName) ? styleName : null;
                figure.removeAttribute("Style");
                if (fill != null) {
                    figure.setAttribute("Fill", fill);
                } else if (look != null) {
                    figure.removeAttribute("Filled");
                }
            } else if (FigureLooks.canBeFilled(kind)) {
                // a line style alone is what it says now too: left as it is
                if (look == null && !isFill(styleName)) {
                    continue;
                }

                const line = look != null ? look.line : null;
                const fill = look != null ? look.fill : styleName;
                if (line != null) {
                    figure.setAttribute("Style", line);
                } else {
                    figure.removeAttribute("Style");
                }

                LegacyShapeStyles.setUnlessDefault(figure, "Outlined", line != null, FigureLooks.outlinedByDefault(kind));
                if (fill != null) {
                    figure.setAttribute("Fill", fill);
                }

                LegacyShapeStyles.setUnlessDefault(figure, "Filled", fill != null, FigureLooks.filledByDefault(kind));
            } else if (look != null) {
                // a figure without an inside (an arc, a vector): the line of the look
                if (look.line != null) {
                    figure.setAttribute("Style", look.line);
                } else {
                    figure.removeAttribute("Style");
                }
            }
        }

        LegacyShapeStyles.nameFillsAlone(styles, figures, looks);
    },

    /**
     * A shape style that was a stroke and a fill came to two styles, Name and NameFill. Where
     * no figure draws its outline in the line after all (a polygon whose sides were drawn
     * already, a path, whose outline is its sides), the line is left out and the fill, the
     * only style made of it, has the name alone.
     */
    nameFillsAlone(styles, figures, looks) {
        if (styles == null) {
            return;
        }

        const named = new Set([...figures.querySelectorAll("[Style]")].map(element => element.getAttribute("Style")));
        const styleOf = name => Xml.elements(styles).find(style => style.getAttribute("Name") === name) ?? null;
        for (const [name, look] of [...looks]) {
            if (look.line == null || look.fill == null || named.has(look.line)) {
                continue;
            }

            styleOf(look.line)?.remove();
            let fill = look.fill;
            const defaultStyle = StyleManager.getNewDrawingDefault(name);
            if (fill !== name && name.length > 0 && styleOf(name) == null && (defaultStyle == null || defaultStyle instanceof FillStyle)) {
                styleOf(fill)?.setAttribute("Name", name);
                for (const element of figures.querySelectorAll("[Fill]")) {
                    if (element.getAttribute("Fill") === fill) {
                        element.setAttribute("Fill", name);
                    }
                }

                fill = name;
            }

            looks.set(name, { line: null, fill });
        }
    },

    /** The shape style a figure of the kind had without saying so, where its default was one; null for a kind whose default was a line */
    oldDefaultOf(kind) {
        return kind.isGraphArea === true ? "GradientGreenOutline"
            : kind.isRegionFigure === true ? "BlueShape"
                : kind.isArc === true && kind.isShapeWithInterior === true ? "OutlinedShape"
                    : kind instanceof PolygonBase || kind.isBezierPath === true ? StyleManager.ShapeStyleName
                        : null;
    },

    /** The style of the parts of an area under a graph that are below the axis: a line and a fill too */
    upgradeBelow(figure, lookOf) {
        const below = Xml.element(figure, "Below");
        const belowStyle = below?.getAttribute("Style") ?? null;
        const look = belowStyle != null ? lookOf(belowStyle) : null;
        if (look == null) {
            return;
        }

        if (look.line != null) {
            below.setAttribute("Style", look.line);
        } else {
            below.removeAttribute("Style");
        }

        if (look.fill != null) {
            below.setAttribute("Fill", look.fill);
        }
    },

    setUnlessDefault(figure, attribute, value, byDefault) {
        if (value === byDefault) {
            figure.removeAttribute(attribute);
        } else {
            figure.setAttribute(attribute, value ? "true" : "false");
        }
    },

    /**
     * Every ShapeStyle of the file in its place as a LineStyle, a FillStyle, or both, and
     * under its name what they are called: the line keeps the name where there is one, the
     * fill is NameFill beside it and keeps the name alone
     */
    splitStyles(styles, looks) {
        const taken = new Set(Xml.elements(styles).map(style => style.getAttribute("Name")).filter(name => name != null));
        for (const shape of Xml.elements(styles, "ShapeStyle")) {
            const name = shape.getAttribute("Name") ?? "";
            const themes = Xml.elements(shape).filter(child => AppTheme.byName(child.localName) != null);
            const alpha = LegacyShapeStyles.alpha;

            const width = shape.getAttribute("StrokeWidth");
            const widthDraws = !(width != null && LegacyShapeStyles.isNumber(width) && Number(width) <= 0);
            const strokeDraws = widthDraws
                && (alpha(shape.getAttribute("Color")) !== 0 || themes.some(theme => theme.getAttribute("Color") != null && alpha(theme.getAttribute("Color")) !== 0));
            const fillShows = Xml.element(shape, "Fill") != null
                || alpha(shape.getAttribute("Fill")) !== 0
                || themes.some(theme => Xml.element(theme, "Fill") != null || theme.getAttribute("Fill") != null && alpha(theme.getAttribute("Fill")) !== 0);
            const filled = shape.getAttribute("IsFilled") !== "false" && fillShows;

            // (a style called SomethingFill keeps that name for its fill)
            taken.delete(name);
            const fillKeepsName = !strokeDraws || name.endsWith("Fill");
            const fillName = filled ? LegacyShapeStyles.freeName(fillKeepsName ? name : name + "Fill", "Fill", FillStyle, taken, fillKeepsName) : null;
            const lineKeepsName = !(filled && fillKeepsName);
            const lineName = strokeDraws ? LegacyShapeStyles.freeName(lineKeepsName ? name : name + "Line", "Line", LineStyle, taken, lineKeepsName) : null;
            if (lineName != null) {
                shape.before(LegacyShapeStyles.part(shape, "LineStyle", lineName, LegacyShapeStyles.LineProperties, themes));
            }

            if (fillName != null) {
                shape.before(LegacyShapeStyles.part(shape, "FillStyle", fillName, LegacyShapeStyles.FillProperties, themes));
            }

            shape.remove();
            looks.set(name, { line: lineName, fill: fillName });
        }
    },

    /**
     * The name for a style made of a shape style: the one wanted, unless another style of
     * the file has it or a default style of the drawing does (which a style of the file
     * replaces by its name) - but a default of the same kind under the shape style's own
     * name is the one it stood for, Shape. Else the name with the suffix (once), then numbered.
     */
    freeName(wanted, suffix, kind, taken, isOriginalName) {
        const isFree = (name, original) => {
            if (name.length === 0 || taken.has(name)) {
                return false;
            }

            const defaultStyle = StyleManager.getNewDrawingDefault(name);
            return defaultStyle == null || original && defaultStyle.constructor === kind;
        };

        let result = wanted;
        if (!isFree(result, isOriginalName)) {
            const stem = wanted.endsWith(suffix) ? wanted : wanted + suffix;
            result = stem;
            for (let i = 2; !isFree(result, false); i++) {
                result = stem + i;
            }
        }

        taken.add(result);
        return result;
    },

    /** A style of the kind with the properties named, from the shape style and from what it says for each theme */
    part(shape, kind, name, properties, themes) {
        const document = shape.ownerDocument;
        const result = document.createElementNS(shape.namespaceURI, kind);
        result.setAttribute("Name", name);
        LegacyShapeStyles.copy(shape, result, properties);
        for (const theme of themes) {
            // an empty one only under a default's name: there it says that the style looks
            // the same under that theme, where the default would look otherwise
            const themed = document.createElementNS(shape.namespaceURI, theme.localName);
            LegacyShapeStyles.copy(theme, themed, properties);
            if (themed.attributes.length > 0 || themed.children.length > 0 || StyleManager.getNewDrawingDefault(name) != null) {
                result.appendChild(themed);
            }
        }

        return result;
    },

    copy(from, to, properties) {
        for (const property of properties) {
            const value = from.getAttribute(property);
            if (value != null) {
                to.setAttribute(property, value);
            }
        }

        // a gradient is a child element named after the property; after the attributes
        for (const property of properties) {
            const element = Xml.element(from, property);
            if (element != null) {
                to.appendChild(element.cloneNode(true));
            }
        }
    },

    /**
     * The sides of the polygons that drew a stroke of their own (SideMaker). A polygon was
     * drawn under every segment and over the polygons before it, so: a side without a
     * visible segment gets one in the polygon's line; a side that an earlier polygon was
     * given takes this one's line, unless that one's is wider and showed from under it; and
     * a segment the file had along the side, which was drawn over the stroke, takes the
     * line only where the stroke was the wider of the two, and so what was seen.
     */
    sideMaker(figures, widthOf) {
        const key = dependency => (dependency.getAttribute("Name") ?? "") + "|" + (dependency.getAttribute("Part") ?? "");
        const names = new Set(Xml.elements(figures).map(figure => figure.getAttribute("Name")).filter(name => name != null));
        const drawn = Xml.elements(figures, "Segment")
            .filter(segment => segment.getAttribute("Visible") !== "false")
            .map(segment => ({ ends: Xml.elements(segment, "Dependency").map(key), segment }))
            .filter(side => side.ends.length === 2);
        const made = new Set();
        let number = 1;
        const setLine = (side, lineName) => {
            if (lineName === StyleManager.LineStyleName) {
                side.removeAttribute("Style");
            } else {
                side.setAttribute("Style", lineName);
            }
        };

        // in the order points get their names: A to Z, then A1 to Z1 (FigureBase.ComparePointNames)
        const splitNumber = name => {
            const letters = name.replace(/\d+$/, "");
            return [letters, Number(name.substring(letters.length) || 0)];
        };
        const comparePointNames = (first, second) => {
            const [firstLetters, firstNumber] = splitNumber(first);
            const [secondLetters, secondNumber] = splitNumber(second);
            return firstNumber !== secondNumber ? firstNumber - secondNumber : firstLetters < secondLetters ? -1 : firstLetters > secondLetters ? 1 : 0;
        };

        // the name a segment on the two points has until somebody names it: AB, AB2 where
        // that is taken; Segment1 on a point that is a part of a figure
        const nameOf = (from, to) => {
            const first = from.getAttribute("Name");
            const second = to.getAttribute("Name");
            if (from.getAttribute("Part") == null && to.getAttribute("Part") == null && first && second) {
                const stem = comparePointNames(first, second) <= 0 ? first + second : second + first;
                for (let i = 1; ; i++) {
                    const candidate = i === 1 ? stem : stem + i;
                    if (!names.has(candidate)) {
                        names.add(candidate);
                        return candidate;
                    }
                }
            }

            let name;
            do {
                name = "Segment" + number++;
            } while (names.has(name));
            names.add(name);
            return name;
        };

        return {
            /** The sides after the polygon in the list, in one step with it and at its Z; none for a hidden polygon, whose stroke was not drawn either */
            addSides(polygon, lineName) {
                if (polygon.getAttribute("Visible") === "false") {
                    return;
                }

                const vertices = Xml.elements(polygon, "Dependency");
                const count = vertices.length;
                if (count < 2) {
                    return;
                }

                const width = widthOf(lineName);
                let last = polygon;
                for (let i = 0; i < (count === 2 ? 1 : count); i++) {
                    const from = vertices[i];
                    const to = vertices[(i + 1) % count];
                    const fromKey = key(from);
                    const toKey = key(to);
                    if (fromKey === toKey) {
                        continue;
                    }

                    const existing = drawn.find(side => side.ends.includes(fromKey) && side.ends.includes(toKey))?.segment;
                    if (existing != null) {
                        const existingWidth = widthOf(existing.getAttribute("Style") ?? StyleManager.LineStyleName);
                        if (made.has(existing) ? width >= existingWidth : width > existingWidth) {
                            setLine(existing, lineName);
                        }

                        continue;
                    }

                    const side = polygon.ownerDocument.createElementNS(polygon.namespaceURI, "Segment");
                    side.setAttribute("Name", nameOf(from, to));
                    setLine(side, lineName);
                    const z = polygon.getAttribute("Z");
                    if (z != null) {
                        side.setAttribute("Z", z);
                    }

                    side.setAttribute("Step", "GroupWithPrevious");
                    side.appendChild(from.cloneNode(true));
                    side.appendChild(to.cloneNode(true));
                    last.after(side);
                    last = side;
                    drawn.push({ ends: [fromKey, toKey], segment: side });
                    made.add(side);
                }
            }
        };
    },

    isNumber(text) {
        return /^\s*[+-]?(\d+\.?\d*|\.\d+)([eE][+-]?\d+)?\s*$/.test(text);
    },

    /** The alpha of a color as a file writes it; 255 for none (the default draws) */
    alpha(color) {
        return color == null || color === "" ? 255 : ColorText.toColor(color).a;
    }
};
