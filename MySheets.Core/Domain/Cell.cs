using System.Globalization;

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
    public object? Value { get; set; }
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
