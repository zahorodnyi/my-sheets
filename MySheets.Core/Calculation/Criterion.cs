using System.Globalization;

namespace MySheets.Core.Calculation;

internal readonly record struct Criterion(string Operator, FormulaValue Target) {
    public static Criterion Parse(FormulaValue value) {
        if (value.Text is not { } text) return new("=", value);

        int length = text switch {
            ['<' or '>', '=', ..] or ['<', '>', ..] => 2,
            ['<' or '>' or '=', ..] => 1,
            _ => 0
        };
        string op = length == 0 ? "=" : text[..length];
        string operand = text[length..];
        if (double.TryParse(operand, NumberStyles.Float, CultureInfo.InvariantCulture, out double number)
            && double.IsFinite(number)) {
            return new(op, FormulaValue.Numeric(number));
        }
        if (bool.TryParse(operand, out bool flag)) return new(op, FormulaValue.Logical(flag));
        return new(op, FormulaValue.String(operand));
    }

    public bool Matches(FormulaValue value) {
        if (Target.IsEmpty) {
            return Operator switch {
                "=" => value.IsEmpty,
                "<>" => !value.IsEmpty,
                _ => false
            };
        }
        // Numeric filters such as ">10" must not pick up text or booleans merely
        // because they sort after all numbers in a formula comparison.
        if (value.IsEmpty || value.IsError) return false;
        if (value.Kind != Target.Kind) return Operator == "<>";
        return value.Compare(Operator, Target);
    }
}
