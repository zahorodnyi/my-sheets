using MySheets.Core.Domain;

namespace MySheets.Tests;

public class CellNumberFormatterTests {
    [Theory]
    [InlineData("12.50", "General", "12.5")]
    [InlineData("true", "General", "TRUE")]
    [InlineData("2026-12-25", "General", "2026-12-25")]
    [InlineData("-0.0", "General", "0")]
    [InlineData("-0.0", "0.00", "0.00")]
    [InlineData("-0.0", "$#,##0.00", "$0.00")]
    [InlineData("-0.001", "0.00", "0.00")]
    [InlineData("-0.001", "$#,##0.00", "$0.00")]
    [InlineData("-0.0001", "0%", "0%")]
    [InlineData("-0.006", "0.00", "-0.01")]
    [InlineData("12.7", "0", "13")]
    [InlineData("12.5", "0.00", "12.50")]
    [InlineData("12345.6", "#,##0.00", "12,345.60")]
    [InlineData("0.15", "0%", "15%")]
    [InlineData("-0.1234", "0.00%", "-12.34%")]
    [InlineData("-1234.5", "$#,##0.00", "-$1,234.50")]
    [InlineData("1234", "€#,##0", "€1,234")]
    [InlineData("1234", "₴#,##0.0", "₴1,234.0")]
    [InlineData("2026-12-25 10:20:30", "yyyy-MM-dd", "2026-12-25")]
    [InlineData("2026-12-25", "dd/MM/yyyy", "25/12/2026")]
    [InlineData("2026-12-25", "MM/dd/yyyy", "12/25/2026")]
    [InlineData("2026-12-25 10:20:30", "yyyy-mm-dd", "2026-12-25")]
    [InlineData("2026-12-25", "dd/mm/yyyy", "25/12/2026")]
    [InlineData("2026-12-25", "mm/dd/yyyy", "12/25/2026")]
    [InlineData("2026-12-25", "0%", "2026-12-25")]
    [InlineData("123", "dd/MM/yyyy", "123")]
    [InlineData("'2026-12-25", "dd/MM/yyyy", "2026-12-25")]
    [InlineData("12.5", "[Red]0.00;[Blue]0", "12.5")]
    [InlineData("12.5", "$#,##0.00%", "12.5")]
    [InlineData("'0012", "0%", "0012")]
    [InlineData("false", "0.00", "FALSE")]
    [InlineData("#ERROR!", "0%", "#ERROR!")]
    [InlineData("#CYCLE!", "0.0", "#CYCLE!")]
    public void FormatsOnlyCompatibleValues(string expression, string format, string expected) {
        var cell = new Cell(0, 0) { Expression = expression, NumberFormat = format };
        Assert.Equal(expected, CellNumberFormatter.Format(cell));
    }

    [Theory]
    [InlineData(5.0, 1, "0.0")]
    [InlineData(5.0, -1, "0")]
    [InlineData(3.14159, 1, "0.000000")]
    [InlineData(3.14159, -1, "0.0000")]
    [InlineData(12.5, -1, "0")]
    [InlineData(null, 1, "0.0")]
    [InlineData(null, -1, "0")]
    [InlineData(1.23e-10, 1, "0.0")]
    [InlineData(0.123456789012, 1, "0.0000000000")]
    public void AdjustsGeneralFromDisplayedPrecision(double? value, int delta, string expected) =>
        Assert.Equal(expected, CellNumberFormatter.AdjustDecimals("General", delta, value));

    [Theory]
    [InlineData("0%", -1, "0%")]
    [InlineData("0.0%", 1, "0.00%")]
    [InlineData("$#,##0.0", -1, "$#,##0")]
    [InlineData("#,##0.00", 20, "#,##0.0000000000")]
    [InlineData("dd/MM/yyyy", 1, "dd/MM/yyyy")]
    [InlineData("custom", -1, "custom")]
    public void AdjustsPrecisionWithinBounds(string format, int delta, string expected) =>
        Assert.Equal(expected, CellNumberFormatter.AdjustDecimals(format, delta));
}
