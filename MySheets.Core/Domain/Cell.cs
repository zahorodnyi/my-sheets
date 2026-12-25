using System.Globalization;
using MySheets.Core.Calculation;

namespace MySheets.Core.Domain;

public enum CellType {
    Text,
    Number,
    Formula,
    Boolean,
    Date,
    Time
}

public class Cell {
    // A leading apostrophe marks the rest of the expression as literal text, as in Excel.
    private const char TextPrefix = '\'';

    public int Row { get; }
    public int Col { get; }

    private string _expression = string.Empty;

    public string Expression {
        get => _expression;
        set {
            _expression = value ?? string.Empty;
            DetermineType();
        }
    }
    // Keep typed errors distinct from formula text such as ="#ERROR!".
    private object? _value;
    public object? Value {
        get => _value is FormulaValue formula ? formula.Result : _value;
        set => _value = value;
    }

    internal FormulaValue CalculationValue {
        get {
            if (Expression.Length == 0) return default;
            if (Type == CellType.Boolean && CellLiteral.TryParse(Expression, out bool flag)) {
                return FormulaValue.Logical(flag);
            }
            return _value switch {
                FormulaValue formula => formula,
                string text => FormulaValue.String(text),
                _ => FormulaValue.FromObject(_value)
            };
        }
        set => _value = value;
    }

    // Saving over a workbook must distinguish an explicit reset to General from an untouched format.
    private string? _numberFormat;
    internal bool HasExplicitNumberFormat => _numberFormat != null;
    public string NumberFormat {
        get => _numberFormat ?? CellDefaults.NumberFormat;
        set => _numberFormat = string.IsNullOrEmpty(value) ? CellDefaults.NumberFormat : value;
    }

    public double FontSize { get; set; } = CellDefaults.FontSize;
    public bool IsBold { get; set; }
    public bool IsItalic { get; set; }
    public string TextColor { get; set; } = CellDefaults.TextColor;
    public string BackgroundColor { get; set; } = CellDefaults.BackgroundColor;
    public string BorderThickness { get; set; } = CellDefaults.BorderThickness;
    public string TextAlignment { get; set; } = CellDefaults.TextAlignment;

    public CellType Type { get; private set; }

    public Cell(int row, int column) {
        ArgumentOutOfRangeException.ThrowIfNegative(row);
        ArgumentOutOfRangeException.ThrowIfNegative(column);
        Row = row;
        Col = column;
        DetermineType();
    }

    /// <summary>Returns the expression that stores <paramref name="text"/> as literal text.</summary>
    public static string ToTextExpression(string text) =>
        text.StartsWith(TextPrefix) || InferType(text, out _) != CellType.Text ? TextPrefix + text : text;

    private void DetermineType() {
        Type = InferType(Expression, out var value);
        // A formula keeps its previous value until the worksheet evaluates it.
        if (Type != CellType.Formula) Value = value;
    }

    private static CellType InferType(string expression, out object value) {
        value = expression;
        if (expression.StartsWith('=')) return CellType.Formula;
        if (expression.StartsWith(TextPrefix)) {
            value = expression[1..];
            return CellType.Text;
        }
        if (double.TryParse(expression, NumberStyles.Any, CultureInfo.InvariantCulture, out double number)) {
            value = number;
            return CellType.Number;
        }
        if (CellLiteral.TryParse(expression, out bool _)) return CellType.Boolean;
        if (CellLiteral.TryParse(expression, out DateTime _)) return CellType.Date;
        if (CellLiteral.TryParse(expression, out TimeSpan _)) return CellType.Time;
        return CellType.Text;
    }
}
