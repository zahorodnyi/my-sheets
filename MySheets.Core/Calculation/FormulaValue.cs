using System.Globalization;

namespace MySheets.Core.Calculation;

// The order of the three nonblank scalar kinds is their comparison order.
internal enum ValueKind { Blank, Number, Text, Boolean, Error, Cycle }

internal readonly record struct FormulaValue {
    public ValueKind Kind { get; }
    public double Number { get; }
    public string? Text { get; }
    public bool IsError => Kind is ValueKind.Error or ValueKind.Cycle;
    public bool IsEmpty => Kind == ValueKind.Blank || Text == "";
    public bool IsTrue => Number != 0;

    private FormulaValue(ValueKind kind, double number = 0, string? text = null) =>
        (Kind, Number, Text) = (kind, number, text);

    public static FormulaValue Error => new(ValueKind.Error);
    public static FormulaValue Cycle => new(ValueKind.Cycle);
    public static FormulaValue Numeric(double value) => double.IsFinite(value) ? new(ValueKind.Number, value) : Error;
    public static FormulaValue Logical(bool value) => new(ValueKind.Boolean, value ? 1 : 0);
    public static FormulaValue String(string text) => new(ValueKind.Text, text: text);

    public static FormulaValue FromObject(object? value) => value switch {
        null => default,
        bool flag => Logical(flag),
        "#ERROR!" => Error,
        "#CYCLE!" => Cycle,
        string text => String(text),
        _ => Numeric(Convert.ToDouble(value, CultureInfo.InvariantCulture))
    };

    // A blank remains distinct from zero until the formula result is published.
    public object Result => Kind switch {
        ValueKind.Text => Text!,
        ValueKind.Boolean => IsTrue,
        ValueKind.Error => "#ERROR!",
        ValueKind.Cycle => "#CYCLE!",
        _ => Number
    };

    public string AsText() => Kind switch {
        ValueKind.Blank => "",
        ValueKind.Boolean => IsTrue ? "TRUE" : "FALSE",
        ValueKind.Number => Number.ToString(CultureInfo.InvariantCulture),
        _ => Text!
    };

    public FormulaValue AsNumber(bool isReference) {
        if (IsError) return this;
        if (Kind != ValueKind.Text) return Numeric(Number);
        if (double.TryParse(Text, NumberStyles.Any, CultureInfo.InvariantCulture, out double number)) {
            return Numeric(number);
        }
        // Existing arithmetic treats a nonnumeric cell reference as zero.
        return isReference ? Numeric(0) : Error;
    }

    public bool Compare(string op, FormulaValue other) {
        int order;
        if (Kind == ValueKind.Text && other.Kind is ValueKind.Text or ValueKind.Blank
            || Kind == ValueKind.Blank && other.Kind == ValueKind.Text) {
            order = string.Compare(Text ?? "", other.Text ?? "", StringComparison.OrdinalIgnoreCase);
        }
        else if (Kind == other.Kind || Kind == ValueKind.Blank || other.Kind == ValueKind.Blank) {
            order = Number.CompareTo(other.Number);
        }
        else {
            order = Kind.CompareTo(other.Kind);
        }
        return op switch {
            "=" => order == 0,
            "<>" => order != 0,
            "<" => order < 0,
            "<=" => order <= 0,
            ">" => order > 0,
            ">=" => order >= 0,
            _ => throw new ArgumentException("Invalid comparison.", nameof(op))
        };
    }
}
