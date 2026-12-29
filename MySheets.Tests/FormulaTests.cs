using MySheets.Core.Calculation;
using MySheets.Core.Domain;
using static MySheets.Tests.FormulaTestHelper;

namespace MySheets.Tests;

public class FormulaTests {
    [Theory]
    [InlineData("=2+2", 4.0)]
    [InlineData("=1000000+2500000", 3500000.0)]
    [InlineData("=5-10", -5.0)]
    [InlineData("=2.5*2", 5.0)]
    [InlineData("=999*0", 0.0)]
    [InlineData("=7/2", 3.5)]
    [InlineData("=2+3*4", 14.0)]
    [InlineData("=10/2-1", 4.0)]
    [InlineData("=10-3-2", 5.0)]
    [InlineData("=100/5/2", 10.0)]
    [InlineData("=20/2*5", 50.0)]
    [InlineData("=1+2+3+4+5+6+7+8+9+10", 55.0)]
    [InlineData("=1*2*3*4", 24.0)]
    [InlineData("=(5)", 5.0)]
    [InlineData("=(2+3)*4", 20.0)]
    [InlineData("=(((1+2)*3)-(4/2))*5", 35.0)]
    [InlineData("=(( ( 2+3 ) ))", 5.0)]
    [InlineData("=-5", -5.0)]
    [InlineData("=+7", 7.0)]
    [InlineData("=2++2", 4.0)]
    [InlineData("=-5+10", 5.0)]
    [InlineData("= 10  +   20 *  3 ", 70.0)]
    public void EvaluatesArithmeticPrecedenceAndWhitespace(string formula, double expected) {
        var sheet = new Worksheet();
        sheet.SetCell(0, 0, formula);
        var cell = sheet.GetCell(0, 0);

        Assert.Equal(CellType.Formula, cell.Type);
        Assert.Equal(expected, cell.Value);
    }

    [Fact]
    public void DivisionPreservesFloatingPointPrecision() {
        var sheet = new Worksheet();
        sheet.SetCell(0, 0, "=10/3");
        Assert.Equal(10.0 / 3.0, Assert.IsType<double>(sheet.GetCell(0, 0).Value), 5);
    }

    [Fact]
    public void PlainTextIsNotEvaluated() {
        var sheet = new Worksheet();
        sheet.SetCell(0, 0, "2+2");
        var cell = sheet.GetCell(0, 0);

        Assert.Equal(CellType.Text, cell.Type);
        Assert.Equal("2+2", cell.Value);
    }

    [Theory]
    [InlineData("=SUM(42)", 42.0)]
    [InlineData("=SUM(1, 2, 3, 4, 5)", 15.0)]
    [InlineData("=SUM(-5, 10, -2)", 3.0)]
    [InlineData("=SUM(0, 0, 0, 0)", 0.0)]
    [InlineData("=AVERAGE(2, 3)", 2.5)]
    [InlineData("=AVERAGE(0, 10)", 5.0)]
    [InlineData("=AVERAGE(-5, 5)", 0.0)]
    [InlineData("= AVERAGE ( 10 ,  20 ,  30 ) ", 20.0)]
    [InlineData("=MAX(777)", 777.0)]
    [InlineData("=MAX(1, 99, 2, 5)", 99.0)]
    [InlineData("=MAX(-5, -1, -20)", -1.0)]
    [InlineData("=MAX(-10, 0, 10)", 10.0)]
    [InlineData("=MAX(5, 5, 5, 5)", 5.0)]
    [InlineData("=MIN(5)", 5.0)]
    [InlineData("=MIN(10, 5, 20)", 5.0)]
    [InlineData("=MIN(-10, 10, 0)", -10.0)]
    [InlineData("=MIN(3, 3, 3)", 3.0)]
    [InlineData("=MEDIAN(5, 1, 9)", 5.0)]
    [InlineData("=MEDIAN(1, 2, 3, 4)", 2.5)]
    [InlineData("=MEDIAN(100, 1, 50, 20)", 35.0)]
    [InlineData("=MEDIAN(-5, 0, 5)", 0.0)]
    [InlineData("=MEDIAN(1, 1, 1, 1)", 1.0)]
    [InlineData("=SUM(MAX(1, 5), MIN(2, 8))", 7.0)]
    [InlineData("=AVERAGE(SUM(10, 10), MAX(10, 30))", 25.0)]
    [InlineData("=MAX(MIN(5, 10), MEDIAN(2, 4, 6))", 5.0)]
    [InlineData("=((SUM(1, 2) * 3) + MAX(5, 2)) / 2", 7.0)]
    [InlineData("=sum(1, 2)", 3.0)]
    [InlineData("=SuM(1, 2)", 3.0)]
    [InlineData("=max(1, 100)", 100.0)]
    [InlineData("=mIn(3, 1, 2)", 1.0)]
    [InlineData("=MeDiAn(1, 3, 5)", 3.0)]
    public void EvaluatesAggregatesNestingAndCaseInsensitivity(string formula, double expected) {
        var sheet = new Worksheet();
        sheet.SetCell(0, 0, formula);
        Assert.Equal(expected, sheet.GetCell(0, 0).Value);
    }

    [Theory]
    [InlineData("SUM", 100, "1", 100.0)]
    [InlineData("AVERAGE", 100, "2", 2.0)]
    public void EvaluatesFunctionsWithManyArguments(string function, int count, string value, double expected) {
        var sheet = new Worksheet();
        var args = string.Join(",", Enumerable.Repeat(value, count));
        sheet.SetCell(0, 0, $"={function}({args})");
        Assert.Equal(expected, sheet.GetCell(0, 0).Value);
    }

    [Theory]
    [InlineData("=AVERAGE(10/0, 5)")]
    [InlineData("=SUM(1, AVERAGE(10/0))")]
    public void FunctionErrorsPropagateFromArguments(string formula) {
        var sheet = new Worksheet();
        sheet.SetCell(0, 0, formula);
        Assert.Equal("#ERROR!", sheet.GetCell(0, 0).Value);
    }

    [Theory]
    [InlineData("=A1", 10.0)]
    [InlineData("=  A1 * 2 ", 20.0)]
    [InlineData("=SUM(A1, A1, A1)", 30.0)]
    [InlineData("=SUM(A1, 5, A2)", 35.0)]
    [InlineData("=SUM(A1, A2, A1, A2)", 60.0)]
    [InlineData("=AVERAGE(A1, 4)", 7.0)]
    public void EvaluatesReferencesInArithmeticAndAggregates(string formula, double expected) {
        var sheet = new Worksheet();
        sheet.SetCell(0, 0, "10");
        sheet.SetCell(1, 0, "20");
        sheet.SetCell(0, 1, formula);
        Assert.Equal(expected, sheet.GetCell(0, 1).Value);
    }

    [Theory]
    [InlineData(0, "10", "=a1 * 2", 20.0)]
    [InlineData(26, "7", "=Aa1 + 1", 8.0)]
    public void ResolvesCaseInsensitiveColumnReferences(int column, string input, string formula, double expected) {
        var sheet = new Worksheet();
        sheet.SetCell(0, column, input);
        sheet.SetCell(0, 1, formula);
        Assert.Equal(expected, sheet.GetCell(0, 1).Value);
    }

    [Fact]
    public void RecalculatesChainedDependenciesOnRepeatedUpdates() {
        var sheet = new Worksheet();
        sheet.SetCell(0, 0, "1");
        for (int i = 1; i < 10; i++) {
            string prevCol = ((char)('A' + i - 1)).ToString();
            sheet.SetCell(0, i, $"={prevCol}1 + 1");
        }

        Assert.Equal(10.0, sheet.GetCell(0, 9).Value);

        sheet.SetCell(0, 0, "5");
        Assert.Equal(14.0, sheet.GetCell(0, 9).Value);

        sheet.SetCell(0, 0, "20");
        Assert.Equal(29.0, sheet.GetCell(0, 9).Value);
    }

    [Fact]
    public void RecalculatesChainedFunctionDependencies() {
        var sheet = new Worksheet();
        sheet.SetCell(0, 0, "1");
        sheet.SetCell(0, 1, "2");
        sheet.SetCell(0, 2, "=SUM(A1, B1)");
        sheet.SetCell(0, 3, "=MAX(C1, 10)");

        Assert.Equal(3.0, sheet.GetCell(0, 2).Value);
        Assert.Equal(10.0, sheet.GetCell(0, 3).Value);

        sheet.SetCell(0, 0, "20");

        Assert.Equal(22.0, sheet.GetCell(0, 2).Value);
        Assert.Equal(22.0, sheet.GetCell(0, 3).Value);
    }

    // A4 is left unallocated to cover sparse range traversal.
    [Theory]
    [InlineData("12", "=SUM(A1:A4)", 12.0)]
    [InlineData("12", "=AVERAGE(A1:A4)", 12.0)]
    [InlineData("12", "=MIN(A1:A4)", 12.0)]
    [InlineData("12", "=MEDIAN(A1:A4)", 12.0)]
    [InlineData("-12", "=MAX(A1:A4)", -12.0)]
    [InlineData("12", "=AVERAGE(A1:A4,6)", 9.0)]
    public void RangeAggregatesSkipEmptyAndTextCells(string number, string formula, double expected) {
        var sheet = new Worksheet();
        sheet.SetCell(0, 0, number);
        sheet.SetCell(1, 0, "label");
        sheet.SetCell(2, 0, "");
        sheet.SetCell(0, 1, formula);
        Assert.Equal(expected, sheet.GetCell(0, 1).Value);
    }

    [Theory]
    [InlineData("=SUM(A1:A3)", 0.0)]
    [InlineData("=AVERAGE(A1:A3)", "#ERROR!")]
    [InlineData("=MIN(A1:A3)", "#ERROR!")]
    [InlineData("=MAX(A1:A3)", "#ERROR!")]
    [InlineData("=MEDIAN(A1:A3)", "#ERROR!")]
    [InlineData("=SUM(1,AVERAGE(A1:A3))", "#ERROR!")]
    public void RangeAggregatesHandleRangesWithoutNumbers(string formula, object expected) {
        var sheet = new Worksheet();
        sheet.SetCell(1, 0, "label");
        sheet.SetCell(0, 1, formula);
        Assert.Equal(expected, sheet.GetCell(0, 1).Value);
    }

    [Theory]
    [InlineData("=A1+1", 1.0)]
    [InlineData("=A2+1", 1.0)]
    [InlineData("=SUM(A1,5)", 5.0)]
    [InlineData("=AVERAGE(A1,10)", 5.0)]
    public void SingleReferenceToEmptyOrTextCellReadsAsZero(string formula, double expected) {
        var sheet = new Worksheet();
        sheet.SetCell(1, 0, "label");
        sheet.SetCell(0, 1, formula);
        Assert.Equal(expected, sheet.GetCell(0, 1).Value);
    }

    [Theory]
    [InlineData("=$A$1+1", 3.0)]
    [InlineData("=$A1*A$2", 6.0)]
    [InlineData("=-$a$1", -2.0)]
    [InlineData("=SUM($A$1:$A$2)", 5.0)]
    [InlineData("=SUM(A$1:$A2,$A$2)", 8.0)]
    public void AbsoluteReferencesEvaluateAndRecalculate(string formula, double expected) {
        var sheet = new Worksheet();
        sheet.SetCell(0, 1, formula);
        sheet.SetCell(0, 0, "2");
        sheet.SetCell(1, 0, "3");
        Assert.True(sheet.IsFormulaValid(formula));
        Assert.Equal(expected, sheet.GetCell(0, 1).Value);
    }

    [Theory]
    [InlineData("=$$A1")]
    [InlineData("=A$$1")]
    [InlineData("=$")]
    [InlineData("=$1")]
    [InlineData("=A$")]
    [InlineData("=A1$")]
    [InlineData("=A$0")]
    [InlineData("=$A$0")]
    [InlineData("=$SUM(1)")]
    [InlineData("=SUM($A$0:A2)")]
    [InlineData("=SUM(A1:$$B2)")]
    public void MalformedAbsoluteReferencesFailValidationAndProduceError(string formula) {
        var sheet = new Worksheet();
        Assert.False(sheet.IsFormulaValid(formula));
        sheet.SetCell(0, 2, formula);
        Assert.Equal("#ERROR!", sheet.GetCell(0, 2).Value);
    }

    [Theory]
    [InlineData("=$A$1")]
    [InlineData("=SUM($A$1:$B$2)")]
    public void AbsoluteSelfReferencesReportCycle(string formula) {
        var sheet = new Worksheet();
        sheet.SetCell(0, 0, formula);
        Assert.Equal("#CYCLE!", sheet.GetCell(0, 0).Value);
    }

    [Theory]
    [InlineData("=$A$1")]
    [InlineData("=$A1")]
    [InlineData("=A$1")]
    [InlineData("=$a$1")]
    [InlineData("=SUM($A$1:$A$1)")]
    public void AbsoluteReferencesResolveToLocalCoordinates(string formula) {
        var result = Evaluate(formula, (sheet, row, col) => {
            Assert.Null(sheet);
            Assert.Equal((0, 0), (row, col));
            return FormulaValue.Numeric(7);
        });
        Assert.Equal(7.0, result);
    }

    [Theory]
    [InlineData("6", "=MIN(A1:A5)", 0.0)]
    [InlineData("-6", "=MAX(A1:A5)", 0.0)]
    [InlineData("6", "=AVERAGE(A1:A5)", 3.0)]
    [InlineData("6", "=MEDIAN(A1:A5)", 3.0)]
    public void RangeAggregatesKeepExplicitZero(string number, string formula, double expected) {
        var sheet = new Worksheet();
        sheet.SetCell(0, 0, "0");
        sheet.SetCell(1, 0, "label");
        sheet.SetCell(2, 0, "");
        sheet.SetCell(4, 0, number);
        sheet.SetCell(0, 1, formula);
        Assert.Equal(expected, sheet.GetCell(0, 1).Value);
    }

    [Theory]
    [InlineData("AVERAGE")]
    [InlineData("MIN")]
    [InlineData("MAX")]
    [InlineData("MEDIAN")]
    public void RangeAggregatesPropagateErrorsAndCycles(string function) {
        var sheet = new Worksheet();
        sheet.SetCell(1, 0, "5");
        sheet.SetCell(0, 1, $"={function}(A1:A3)");

        sheet.SetCell(0, 0, "=1/0");
        Assert.Equal("#ERROR!", sheet.GetCell(0, 1).Value);

        sheet.SetCell(0, 0, "=A1");
        Assert.Equal("#CYCLE!", sheet.GetCell(0, 1).Value);

        sheet.SetCell(0, 0, "5");
        Assert.Equal(5.0, sheet.GetCell(0, 1).Value);
    }
}
