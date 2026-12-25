using System.Globalization;
using System.Text.RegularExpressions;

namespace MySheets.Core.Domain;

public static partial class CellNumberFormatter {
    // Only pass the subset shared by Excel and .NET to double.ToString.
    [GeneratedRegex(@"\A(?<whole>0|[$€₴]?#,##0)(?:\.(?<fraction>0{1,10}))?(?<percent>%?)\z")]
    private static partial Regex NumericFormat();

    public static string Format(Cell cell) {
        var format = cell.NumberFormat;
        if (cell.Value is double number) {
            return number.ToString(NumericFormat().IsMatch(format) ? format : null, CultureInfo.InvariantCulture);
        }
        if (cell.Type == CellType.Date && format is "yyyy-MM-dd" or "dd/MM/yyyy" or "MM/dd/yyyy"
            && CellLiteral.TryParse(cell.Expression, out DateTime date)) {
            return date.ToString(format, CultureInfo.InvariantCulture);
        }
        if (cell.Type == CellType.Boolean && CellLiteral.TryParse(cell.Expression, out bool flag)) {
            return CellLiteral.Format(flag);
        }
        return cell.Value is bool result ? CellLiteral.Format(result) : cell.Value?.ToString() ?? string.Empty;
    }

    public static string AdjustDecimals(string currentFormat, int delta) {
        if (delta == 0) return currentFormat;
        if (currentFormat == CellDefaults.NumberFormat) currentFormat = delta > 0 ? "0.0" : "0.00";
        var match = NumericFormat().Match(currentFormat);
        if (!match.Success) return currentFormat;

        int places = (int)Math.Clamp(match.Groups["fraction"].Length + (long)delta, 0, 10);
        string fraction = places == 0 ? "" : "." + new string('0', places);
        return match.Groups["whole"].Value + fraction + match.Groups["percent"].Value;
    }
}
