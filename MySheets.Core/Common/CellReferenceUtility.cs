using System.Text.RegularExpressions;

namespace MySheets.Core.Common;

public static partial class CellReferenceUtility {
    [GeneratedRegex(@"\A\$?([A-Za-z]+)\$?([1-9][0-9]*)\z")]
    private static partial Regex ReferenceRegex();

    // Consume literals first, including an unfinished literal while editing.
    private const string QuotedText = "\"(?:[^\"]|\"\")*(?:\"|\\z)";

    internal const string SheetPrefix = @"(?:'(?:[^']|'')+'|[\w.]+)!";
    private const string TextOrPrefix = QuotedText + "|" + SheetPrefix;

    [GeneratedRegex(TextOrPrefix)]
    private static partial Regex SheetPrefixRegex();

    internal static string UnquoteSheetName(string name) =>
        name.StartsWith('\'') ? name[1..^1].Replace("''", "'") : name;

    [GeneratedRegex(@"\A[\p{L}_][\w.]*\z")]
    private static partial Regex IdentifierRegex();

    [GeneratedRegex(@"\A(?:R[0-9]*C[0-9]*|TRUE|FALSE)\z", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant)]
    private static partial Regex ReservedNameRegex();

    [GeneratedRegex(@"\A[A-Za-z]{1,3}[1-9][0-9]{0,6}\z")]
    private static partial Regex ExcelAddressRegex();

    internal static string FormatSheetName(string name) {
        // Only A1 through XFD1048576 are Excel addresses. Sheet1 is an ordinary identifier.
        bool address = ExcelAddressRegex().IsMatch(name)
            && ParseReference(name) is { Row: < 1_048_576, Col: < 16_384 };
        return address || ReservedNameRegex().IsMatch(name) || !IdentifierRegex().IsMatch(name)
            ? "'" + name.Replace("'", "''") + "'" : name;
    }

    internal static string QuoteSheetNamesForExcel(string formula) =>
        SheetPrefixRegex().Replace(formula, match => match.Value[0] is '"' or '\''
            ? match.Value : FormatSheetName(match.Value[..^1]) + "!");

    internal static bool ReferencesSheet(string formula, string name) =>
        SheetPrefixRegex().Matches(formula).Any(match => IsSheetPrefix(match, name));

    private static bool IsSheetPrefix(Match match, string name) =>
        !match.Value.StartsWith('"') && UnquoteSheetName(match.Value[..^1]).Equals(name, StringComparison.OrdinalIgnoreCase);

    internal static string RenameSheetReferences(string formula, string oldName, string newName) =>
        SheetPrefixRegex().Replace(formula, match =>
            IsSheetPrefix(match, oldName)
                ? FormatSheetName(newName) + "!" : match.Value);

    [GeneratedRegex(TextOrPrefix + @"|(?<![\w:$])\$?[A-Za-z]+\$?[1-9][0-9]*(?![\w:$])")]
    private static partial Regex StandaloneReferenceRegex();

    // Unlike dependency extraction, shifting also visits both endpoints of a range.
    // A name like LOG10 followed by an opening parenthesis is a function call.
    [GeneratedRegex(TextOrPrefix + @"|(?<![\w$])\$?[A-Za-z]+\$?[1-9][0-9]*(?![\w$]|\s*\()")]
    private static partial Regex FormulaReferenceRegex();

    public static string ShiftFormulaReferences(string? formula, int rowDelta, int colDelta) {
        if (formula == null || !formula.StartsWith('=') || (rowDelta == 0 && colDelta == 0)) {
            return formula ?? string.Empty;
        }

        return FormulaReferenceRegex().Replace(formula, match => {
            string reference = match.Value;
            if (reference.StartsWith('"') || reference.EndsWith('!')) return reference;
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
            if (!match.Value.StartsWith('"') && !match.Value.EndsWith('!')) yield return ParseReference(match.Value);
        }
    }

    public static IEnumerable<(int Row, int Col)> ParseRange(string rangeExpression) =>
        CellRange.Parse(rangeExpression).Cells();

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
