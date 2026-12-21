using System.Globalization;

namespace MySheets.Core.Domain;

public enum CellType {
    Text,
    Number,
    Formula
}

public class Cell {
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

    private void DetermineType() {
        if (Expression.StartsWith('=')) {
            Type = CellType.Formula;
        }
        else if (double.TryParse(Expression, NumberStyles.Any, CultureInfo.InvariantCulture, out double numberResult)) {
            Type = CellType.Number;
            Value = numberResult;
        }
        else {
            Type = CellType.Text;
            Value = Expression;
        }
    }
}
