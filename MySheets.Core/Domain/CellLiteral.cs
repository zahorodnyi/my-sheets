using System.Globalization;
using System.Text.RegularExpressions;

namespace MySheets.Core.Domain;

/// <summary>Culture-independent text forms of the boolean, date and time values a cell can hold.</summary>
internal static partial class CellLiteral {
    /// <summary>Excel serial number of the day after 9999-12-31, the last one it can display.</summary>
    public const double MaxDateSerial = 2958466;

    private const string DateFormat = "yyyy-MM-dd";
    private const string DateTimeFormat = "yyyy-MM-dd HH:mm:ss.FFF";

    // Day zero of the Excel calendar; earlier dates have no serial number.
    private static readonly DateTime MinDate = new(1899, 12, 31);

    [GeneratedRegex(@"\A([0-9]{1,8}):([0-5][0-9]):([0-5][0-9](?:\.[0-9]{1,3})?)\z")]
    private static partial Regex TimeRegex();

    public static string Format(bool value) => value ? "TRUE" : "FALSE";

    public static string Format(DateTime value) =>
        value.ToString(value.TimeOfDay == TimeSpan.Zero ? DateFormat : DateTimeFormat, CultureInfo.InvariantCulture);

    public static string Format(TimeSpan value) =>
        string.Create(CultureInfo.InvariantCulture, $"{(long)value.TotalHours}:{value:mm\\:ss\\.FFF}").TrimEnd('.');

    public static bool TryParse(string text, out bool value) => bool.TryParse(text, out value);

    public static bool TryParse(string text, out DateTime value) =>
        DateTime.TryParseExact(text, [DateFormat, DateTimeFormat], CultureInfo.InvariantCulture, DateTimeStyles.None, out value)
        && value >= MinDate;

    public static bool TryParse(string text, out TimeSpan value) {
        var match = TimeRegex().Match(text);
        value = match.Success
            ? TimeSpan.FromHours(int.Parse(match.Groups[1].ValueSpan, CultureInfo.InvariantCulture))
                + TimeSpan.FromMinutes(int.Parse(match.Groups[2].ValueSpan, CultureInfo.InvariantCulture))
                + TimeSpan.FromSeconds(double.Parse(match.Groups[3].ValueSpan, CultureInfo.InvariantCulture))
            : default;
        return match.Success && value.TotalDays < MaxDateSerial;
    }
}
