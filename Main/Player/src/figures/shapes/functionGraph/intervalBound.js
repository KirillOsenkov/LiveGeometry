// Port of Main/Avalonia/LiveGeometry/Figures/Shapes/FunctionGraph/IntervalBound.cs: one end
// of the interval of x a function graph is drawn over, or an area under a graph is taken
// over: an expression for x, or the name of a point, which stands for its X. Empty, it is
// no end. Left out: renames.

class IntervalBound {
    constructor(owner) {
        this.owner = owner;
        this.text = "";
        this.valueFunction = null;
        this.dependencies = [];
    }

    /** Whether there is no end on this side */
    get isOpen() {
        return this.text === "";
    }

    /** Whether the text has compiled, or there is none to compile */
    get isCompiled() {
        return this.isOpen || this.valueFunction != null;
    }

    setText(text) {
        this.text = (text ?? "").trim();
        this.valueFunction = null;
        this.dependencies = [];
    }

    /** Where the end is: x; NaN when it has none now or the text doesn't compile */
    get value() {
        if (this.valueFunction == null) {
            return NaN;
        }

        try {
            const result = this.valueFunction();
            return isValidValue(result) ? result : NaN;
        } catch (error) {
            return NaN;
        }
    }

    /** Compiles the text in the owner's drawing; true when it compiled or there is none */
    compile() {
        this.valueFunction = null;
        this.dependencies = [];
        if (this.isOpen || this.owner.drawing == null) {
            return this.isOpen;
        }

        const result = IntervalBound.compile(this.owner.drawing, this.text, figure => !figure.dependsOn(this.owner));
        if (!result.isSuccess) {
            return false;
        }

        this.valueFunction = result.expression;
        this.dependencies = [...result.dependencies];
        return true;
    }

    /** The text as a number: an expression, or the name of a point alone, which is its X */
    static compile(drawing, text, isFigureAllowed) {
        const result = Compiler.instance.compileExpression(drawing, text, isFigureAllowed);
        if (result.isSuccess || text === "") {
            return result;
        }

        const asPoint = Compiler.instance.compileExpression(drawing, text.trim() + ".X", isFigureAllowed);
        return asPoint.isSuccess ? asPoint : result;
    }
}
