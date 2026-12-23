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

    [Theory]
    [InlineData("$B$3")]
    [InlineData("$B3")]
    [InlineData("B$3")]
    [InlineData("$b$3")]
    public void AbsoluteAndMixedReferencesParse(string reference) {
        Assert.Equal((2, 1), CellReferenceUtility.ParseReference(reference));
        Assert.Equal([(2, 1)], CellReferenceUtility.ExtractReferences($"={reference}+1"));
    }

    [Theory]
    [InlineData("$$A1")]
    [InlineData("A$$1")]
    [InlineData("$")]
    [InlineData("$1")]
    [InlineData("$A")]
    [InlineData("A$")]
    [InlineData("A1$")]
    [InlineData("A$0")]
    [InlineData("$A$0")]
    public void MalformedAbsoluteReferenceIsRejected(string reference) {
        Assert.Throws<ArgumentException>(() => CellReferenceUtility.ParseReference(reference));
        Assert.Empty(CellReferenceUtility.ExtractReferences($"={reference}+1"));
    }

    [Fact]
    public void AbsoluteRangesExpandAndAreNotStandaloneReferences() {
        Assert.Equal([(0, 0), (0, 1), (1, 0), (1, 1)], CellReferenceUtility.ParseRange("$B$2:A$1"));
        Assert.Equal([(0, 2)], CellReferenceUtility.ExtractReferences("=SUM($A$1:$B$2,A$1:$B2)+$C$1"));
    }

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
