using System.Text.RegularExpressions;

namespace MySheets.Core.Common;

public static partial class CellReferenceUtility {
    [GeneratedRegex(@"\A\$?([A-Za-z]+)\$?([1-9][0-9]*)\z")]
    private static partial Regex ReferenceRegex();

    // Consume literals first, including an unfinished literal while editing.
    private const string QuotedText = "\"(?:[^\"]|\"\")*(?:\"|\\z)";

    [GeneratedRegex(QuotedText + @"|(?<![\w:$])\$?[A-Za-z]+\$?[1-9][0-9]*(?![\w:$])")]
    private static partial Regex StandaloneReferenceRegex();

    // Unlike dependency extraction, shifting also visits both endpoints of a range.
    // A name like LOG10 followed by an opening parenthesis is a function call.
    [GeneratedRegex(QuotedText + @"|(?<![\w$])\$?[A-Za-z]+\$?[1-9][0-9]*(?![\w$]|\s*\()")]
    private static partial Regex FormulaReferenceRegex();

    public static string ShiftFormulaReferences(string? formula, int rowDelta, int colDelta) {
        if (formula == null || !formula.StartsWith('=') || (rowDelta == 0 && colDelta == 0)) {
            return formula ?? string.Empty;
        }

        return FormulaReferenceRegex().Replace(formula, match => {
            string reference = match.Value;
            if (reference.StartsWith('"')) return reference;
            bool lockColumn = reference.StartsWith('$');
            bool lockRow = reference.IndexOf('$', 1) >= 0;
            try {
                var (row, col) = ParseReference(reference);
                long newRow = lockRow ? row : (long)row + rowDelta;
                long newCol = lockColumn ? col : (long)col + colDelta;
                // ParseReference stores the one-based row number in an int.
                if (newRow is < 0 or >= int.MaxValue || newCol is < 0 or > int.MaxValue) {
                    return "#REF!";
                }
                if (newRow == row && newCol == col) return reference;
                return (lockColumn ? "$" : "") + GetColumnName((int)newCol)
                    + (lockRow ? "$" : "") + (newRow + 1);
            }
            catch (ArgumentException) {
                return "#REF!";
            }
        });
    }

    public static (int Row, int Col) ParseReference(string reference) {
        var match = ReferenceRegex().Match(reference);
        if (!match.Success || !int.TryParse(match.Groups[2].Value, out var row)) {
            throw new ArgumentException("Invalid cell reference.", nameof(reference));
        }

        long column = 0;
        foreach (char c in match.Groups[1].ValueSpan) {
            column = column * 26 + char.ToUpperInvariant(c) - 'A' + 1;
            if (column - 1 > int.MaxValue) {
                throw new ArgumentException("Column out of range.", nameof(reference));
            }
        }
        return (row - 1, (int)(column - 1));
    }

    public static IEnumerable<(int Row, int Col)> ExtractReferences(string formula) {
        foreach (Match match in StandaloneReferenceRegex().Matches(formula)) {
            if (!match.Value.StartsWith('"')) yield return ParseReference(match.Value);
        }
    }

    public static IEnumerable<(int Row, int Col)> ParseRange(string rangeExpression) {
        var parts = rangeExpression.Split(':');
        if (parts.Length != 2) throw new ArgumentException("Invalid range format");

        var start = ParseReference(parts[0]);
        var end = ParseReference(parts[1]);

        int r1 = Math.Min(start.Row, end.Row);
        int r2 = Math.Max(start.Row, end.Row);
        int c1 = Math.Min(start.Col, end.Col);
        int c2 = Math.Max(start.Col, end.Col);

        for (int r = r1; r <= r2; r++) {
            for (long c = c1; c <= c2; c++) {
                yield return (r, (int)c);
            }
        }
    }

    public static string GetColumnName(int index) {
        ArgumentOutOfRangeException.ThrowIfNegative(index);
        string name = string.Empty;
        for (long n = (long)index + 1; n > 0; n /= 26) {
            n--;
            name = (char)('A' + n % 26) + name;
        }
        return name;
    }
}
