using MySheets.Core.Common;
using MySheets.Core.Domain;

namespace MySheets.Tests;

public class CellReferenceUtilityTests {
    [Theory]
    [InlineData("=IF(A1>0, \"A1\", \"B1:B5\")", "=IF(B2>0, \"A1\", \"B1:B5\")")]
    [InlineData("=\"say \"\"C3\"\" $D4\"&A1", "=\"say \"\"C3\"\" $D4\"&B2")]
    [InlineData("=A1&\"unfinished B1", "=B2&\"unfinished B1")]
    public void OnlyUnquotedReferencesAreExtractedAndShifted(string formula, string shifted) {
        Assert.Equal([(0, 0)], CellReferenceUtility.ExtractReferences(formula));
        Assert.Equal(shifted, CellReferenceUtility.ShiftFormulaReferences(formula, 1, 1));
    }

    [Theory]
    [InlineData("=Sheet2!A1+SUM('My Sheet'!A1:B5)", 1, 0, "=Sheet2!A2+SUM('My Sheet'!A2:B6)")]
    [InlineData("='Q1 ''26'!$A1+'B2'!B$5", 1, 1, "='Q1 ''26'!$A2+'B2'!C$5")]
    [InlineData(null, 1, 2, "")]
    [InlineData("", 1, 2, "")]
    [InlineData("A1:B2", 1, 2, "A1:B2")]
    [InlineData("=a1+$B2", 0, 0, "=a1+$B2")]
    [InlineData("=LOG10(A1)", 1, 1, "=LOG10(B2)")]
    [InlineData("=LOG10 (A1)+LOG10", 1, 0, "=LOG10 (A2)+LOG11")]
    [InlineData("=Z9+$A$1+$A1+A$1", 2, 1, "=AA11+$A$1+$A3+B$1")]
    [InlineData("=SUM($A$1:B5,A$1:$B5)+AVERAGE(A1:B2)", 2, 1, "=SUM($A$1:C7,B$1:$B7)+AVERAGE(B3:C4)")]
    [InlineData("=MAX(MIN(C3,12.5),MEDIAN(B2:D4))+1E2", -1, -1, "=MAX(MIN(B2,12.5),MEDIAN(A1:C3))+1E2")]
    [InlineData("=SUM(A1:B2)+A$2+$A1+$A$1", -1, -1, "=SUM(#REF!:A1)+#REF!+#REF!+$A$1")]
    [InlineData("=A2147483647+B1", 1, int.MaxValue, "=#REF!+#REF!")]
    [InlineData("=ABCDEFGHIJ1+B999999999999", 1, 1, "=#REF!+#REF!")]
    [InlineData("=B2+$B$1", int.MinValue, int.MinValue, "=#REF!+$B$1")]
    public void ShiftReferences(string? formula, int rows, int columns, string expected) =>
        Assert.Equal(expected, CellReferenceUtility.ShiftFormulaReferences(formula, rows, columns));

    [Fact]
    public void ShiftCanReachLastColumnButCannotGoBeyondIt() {
        string last = CellReferenceUtility.GetColumnName(int.MaxValue);
        Assert.Equal($"={last}1", CellReferenceUtility.ShiftFormulaReferences("=A1", 0, int.MaxValue));
        Assert.Equal("=#REF!", CellReferenceUtility.ShiftFormulaReferences($"={last}1", 0, 1));
    }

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
