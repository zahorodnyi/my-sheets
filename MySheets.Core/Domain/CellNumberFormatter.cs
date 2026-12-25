using System.Globalization;
using System.Text.RegularExpressions;

namespace MySheets.Core.Domain;

public static partial class CellNumberFormatter {
    // Only pass the subset shared by Excel and .NET to double.ToString.
    [GeneratedRegex(@"\A(?![$€₴].*%)(?<whole>0|[$€₴]?#,##0)(?:\.(?<fraction>0{1,10}))?(?<percent>%?)\z")]
    private static partial Regex NumericFormat();

    public static string Format(Cell cell) {
        var format = cell.NumberFormat;
        if (cell.Value is double number) {
            if (number == 0) number = 0; // Normalize negative zero.
            string text = number.ToString(NumericFormat().IsMatch(format) ? format : null, CultureInfo.InvariantCulture);
            // A negative value may also round to zero at the displayed precision.
            if (number < 0 && double.IsFinite(number) && text.StartsWith('-') && !text.AsSpan(1).ContainsAnyInRange('1', '9')) {
                return text[1..];
            }
            return text;
        }
        if (cell.Type == CellType.Date && CellLiteral.TryParse(cell.Expression, out DateTime date)) {
            // Excel uses lowercase m for months, while .NET uses it for minutes.
            string? pattern = format.ToLowerInvariant() switch {
                "yyyy-mm-dd" => "yyyy-MM-dd",
                "dd/mm/yyyy" => "dd/MM/yyyy",
                "mm/dd/yyyy" => "MM/dd/yyyy",
                _ => null
            };
            if (pattern != null) return date.ToString(pattern, CultureInfo.InvariantCulture);
        }
        if (cell.Type == CellType.Boolean && CellLiteral.TryParse(cell.Expression, out bool flag)) {
            return CellLiteral.Format(flag);
        }
        return cell.Value is bool result ? CellLiteral.Format(result) : cell.Value?.ToString() ?? string.Empty;
    }

    public static string AdjustDecimals(string currentFormat, int delta, object? value = null) {
        if (delta == 0) return currentFormat;
        bool general = currentFormat == CellDefaults.NumberFormat;
        var match = NumericFormat().Match(general ? "0" : currentFormat);
        if (!match.Success) return currentFormat;

        int basePlaces = general ? GeneralDecimalPlaces(value) : match.Groups["fraction"].Length;
        int places = (int)Math.Clamp(basePlaces + (long)delta, 0, 10);
        string fraction = places == 0 ? "" : "." + new string('0', places);
        return match.Groups["whole"].Value + fraction + match.Groups["percent"].Value;
    }

    private static int GeneralDecimalPlaces(object? value) {
        if (value is not double number || !double.IsFinite(number)) return 0;
        string text = number.ToString(CultureInfo.InvariantCulture);
        int point = text.IndexOf('.');
        return point < 0 || text.Contains('E', StringComparison.OrdinalIgnoreCase) ? 0 : text.Length - point - 1;
    }
}
