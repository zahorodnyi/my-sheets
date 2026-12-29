using MySheets.Core.Domain;

namespace MySheets.Tests;

public class CellTests {
    [Theory]
    [InlineData("12.5", CellType.Number)]
    [InlineData("=A1", CellType.Formula)]
    [InlineData("true", CellType.Boolean)]
    [InlineData("2024-01-15", CellType.Date)]
    [InlineData("2024-01-15 10:20:30", CellType.Date)]
    [InlineData("37:20:05", CellType.Time)]
    [InlineData("0001-01-01", CellType.Text)]
    [InlineData("2024-02-30", CellType.Text)]
    [InlineData("15/01/2024", CellType.Text)]
    [InlineData("10:75:00", CellType.Text)]
    [InlineData("71003183:59:59", CellType.Time)]
    [InlineData("71003184:00:00", CellType.Text)]
    [InlineData("'12.5", CellType.Text)]
    [InlineData("'=A1", CellType.Text)]
    public void InfersTypeFromExpression(string expression, CellType expected) {
        Assert.Equal(expected, new Cell(0, 0) { Expression = expression }.Type);
    }

    [Theory]
    [InlineData("plain", "plain")]
    [InlineData("", "")]
    [InlineData("00123", "'00123")]
    [InlineData("=2+3", "'=2+3")]
    [InlineData("'x", "''x")]
    public void TextExpressionKeepsTextLiteral(string text, string expected) {
        var cell = new Cell(0, 0) { Expression = Cell.ToTextExpression(text) };
        Assert.Equal(expected, cell.Expression);
        Assert.Equal(CellType.Text, cell.Type);
        Assert.Equal(text, cell.Value);
    }

    [Fact]
    public void FormulasReadNumericTextButNotFormulaText() {
        var sheet = new Worksheet();
        sheet.SetCell(0, 0, "'00123");
        sheet.SetCell(1, 0, "'=2+3");
        sheet.SetCell(2, 0, "=A1+A2");
        Assert.Equal(123.0, sheet.GetCell(2, 0).Value);
    }

    [Fact]
    public void NegativeCoordinatesReportTheirParameter() {
        Assert.Throws<ArgumentOutOfRangeException>("row", () => new Cell(-1, 0));
        Assert.Throws<ArgumentOutOfRangeException>("column", () => new Cell(0, -1));
    }

    [Theory]
    [InlineData(null)]
    [InlineData("")]
    public void ClearingExpressionResetsValue(string? expression) {
        var cell = new Cell(0, 0) { Expression = "42" };
        cell.Expression = expression!;
        Assert.Equal("", cell.Value);
        Assert.Equal("", cell.Expression);
        Assert.Equal(CellType.Text, cell.Type);
    }
}
