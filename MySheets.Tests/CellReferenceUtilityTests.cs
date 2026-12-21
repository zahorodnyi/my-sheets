using MySheets.Core.Common;
using MySheets.Core.Domain;

namespace MySheets.Tests;

public class CellReferenceUtilityTests {
    [Theory]
    [InlineData("A", 0)]
    [InlineData("Z", 25)]
    [InlineData("AA", 26)]
    [InlineData("ZZ", 701)]
    [InlineData("AAA", 702)]
    [InlineData("fooA", 115986)]
    public void ColumnsRoundTrip(string name, int index) {
        Assert.Equal(name.ToUpperInvariant(), CellReferenceUtility.GetColumnName(index));
        Assert.Equal((8, index), CellReferenceUtility.ParseReference(name + "9"));
    }

    [Theory]
    [InlineData("")]
    [InlineData("A0")]
    [InlineData("A01")]
    [InlineData("fooA1bar")]
    [InlineData("A1\n")]
    [InlineData(" A1")]
    [InlineData("A2147483648")]
    [InlineData("ABCDEFGHIJ1")]
    public void InvalidReferenceThrows(string reference) =>
        Assert.Throws<ArgumentException>(() => CellReferenceUtility.ParseReference(reference));

    [Fact]
    public void ReversedRangeExpandsInRowOrder() {
        Assert.Equal([(0, 0), (0, 1), (1, 0), (1, 1)], CellReferenceUtility.ParseRange("b2:A1"));
        Assert.Equal([(0, 2)], CellReferenceUtility.ExtractReferences("=SUM(A1:B2)+C1"));
    }

    [Fact]
    public void NegativeCoordinatesReportTheirParameter() {
        Assert.Throws<ArgumentOutOfRangeException>("index", () => CellReferenceUtility.GetColumnName(-1));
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
