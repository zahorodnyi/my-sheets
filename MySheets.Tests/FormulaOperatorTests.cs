using System.Globalization;
using MySheets.Core.Calculation;
using MySheets.Core.Domain;
using static MySheets.Tests.FormulaTestHelper;

namespace MySheets.Tests;

public class FormulaOperatorTests {
    [Theory]
    [InlineData("b2:A1")]
    [InlineData("$B$2:A$1")]
    public void ReversedRangesResolveInRowOrder(string range) {
        var addresses = new List<(int Row, int Col)>();
        Evaluate($"=SUM({range})+C1", (_, row, col) => {
            addresses.Add((row, col));
            return FormulaValue.Numeric(1);
        });
        Assert.Equal([(0, 0), (0, 1), (1, 0), (1, 1), (0, 2)], addresses);
    }

    [Fact]
    public void RangeLimitAppliesToEachRectangleIndependently() {
        var sheet = new Worksheet();
        Assert.True(sheet.IsFormulaValid("=SUM(A1:A1048576,B524288:A1)"));
        Assert.False(sheet.IsFormulaValid("=SUM(A1:A1048577)"));
        Assert.False(sheet.IsFormulaValid("=SUM(B524289:A1)"));
        Assert.False(sheet.IsFormulaValid("=SUM(A1:D1073741824)"));
    }

    [Fact]
    public void ParserLimitsNesting() {
        var sheet = new Worksheet();
        Assert.True(sheet.IsFormulaValid("=" + new string('-', 256) + "1"));
        Assert.False(sheet.IsFormulaValid("=" + new string('-', 257) + "1"));
    }

    [Fact]
    public void LongLeftAssociativeChainTracksItsInput() {
        var sheet = new Worksheet();
        sheet.SetCell(0, 1, "=A1" + string.Concat(Enumerable.Repeat("-1", 10000)));
        sheet.SetCell(0, 0, "1");
        Assert.Equal(-9999d, sheet.GetCell(0, 1).Value);
    }

    [Theory]
    [InlineData("=AVERAGE(B1:B1)", 0.0)]
    [InlineData("=MIN(B1:B1)", 0.0)]
    [InlineData("=MAX(B1:B1)", 0.0)]
    [InlineData("=MEDIAN(B1:B1)", 0.0)]
    [InlineData("=COUNT(B1:B1)", 1.0)]
    [InlineData("=COUNTA(B1:B1)", 1.0)]
    [InlineData("=B1&\"x\"", "0x")]
    [InlineData("=B1=\"\"", false)]
    [InlineData("=COUNTIF(B1:B1,0)", 1.0)]
    [InlineData("=AND(B1:B1)", false)]
    public void DownstreamFormulasReadPublishedBlankAsZero(string formula, object expected) {
        var sheet = new Worksheet();
        sheet.SetCell(0, 1, "=A1");
        sheet.SetCell(0, 2, formula);
        Assert.Equal(0.0, sheet.GetCell(0, 1).Value);
        Assert.Equal(expected, sheet.GetCell(0, 2).Value);

        sheet.SetCell(0, 0, "7");
        sheet.SetCell(0, 0, "");
        Assert.Equal(expected, sheet.GetCell(0, 2).Value);
    }

    [Theory]
    [InlineData("=IF(TRUE,A1,5)")]
    [InlineData("=IFERROR(A1,5)")]
    public void BlankBecomesZeroOnlyAtTheFormulaBoundary(string formula) {
        var sheet = new Worksheet();
        sheet.SetCell(0, 1, formula);
        sheet.SetCell(0, 2, "=A1=\"\"");
        sheet.SetCell(0, 3, "=COUNTA(A1)");
        sheet.SetCell(0, 4, "=COUNT(B1)");
        Assert.Equal(true, sheet.GetCell(0, 2).Value);
        Assert.Equal(0.0, sheet.GetCell(0, 3).Value);
        Assert.Equal(1.0, sheet.GetCell(0, 4).Value);
    }

    [Theory]
    [InlineData("=-0")]
    [InlineData("=ROUND(-0.4,0)")]
    public void ZeroHasNoNegativeSign(string formula) {
        Assert.False(double.IsNegative(Assert.IsType<double>(Evaluate(formula))));
        Assert.Equal("0x", Evaluate(formula + "&\"x\""));
    }

    [Theory]
    [InlineData("=2^3^2", 512.0)]
    [InlineData("=-2^2", -4.0)]
    [InlineData("=(-2)^2", 4.0)]
    [InlineData("=2^-2", .25)]
    [InlineData("=2*+3^2+.5", 18.5)]
    [InlineData("=(-2)^.5", "#ERROR!")]
    [InlineData("=10^400", "#ERROR!")]
    [InlineData("=10^400*0", "#ERROR!")]
    [InlineData("=0^-1", "#ERROR!")]
    [InlineData("=\"say \"\"hi\"\"\"", "say \"hi\"")]
    [InlineData("=1+2&\"x\"&3*2", "3x6")]
    [InlineData("=True&false&A1&2.5", "TRUEFALSE2.5")]
    [InlineData("=\"text\"&1/0", "#ERROR!")]
    [InlineData("=1&2=\"12\"", true)]
    [InlineData("=\"Foo\"=\"fOO\"", true)]
    [InlineData("=\"apple\"<\"Z\"", true)]
    [InlineData("=false<TRUE", true)]
    [InlineData("=1=\"1\"", false)]
    [InlineData("=1<>\"1\"", true)]
    [InlineData("=\"a\">999", true)]
    [InlineData("=TRUE>\"z\"", true)]
    [InlineData("=3>=2+1", true)]
    [InlineData("=3<=2", false)]
    [InlineData("=A1=B1", true)]
    [InlineData("=A1=0", true)]
    [InlineData("=FALSE=A1", true)]
    [InlineData("=A1=\"\"", true)]
    [InlineData("=\"\">A1", false)]
    [InlineData("=A1<TRUE", true)]
    public void EvaluatesTypedOperators(string formula, object expected) {
        Assert.Equal(expected, Evaluate(formula));
    }

    [Theory]
    [InlineData("=A1:B2")]
    [InlineData("=SUM(A1:B2+1)")]
    [InlineData("=SUM(1+A1:B2)")]
    [InlineData("=SUM((A1:B2))")]
    [InlineData("=SUM(-A1:B2)")]
    [InlineData("=\"abc")]
    [InlineData("=\"abc\"\"")]
    [InlineData("=1==1")]
    [InlineData("=42^")]
    [InlineData("=TRUE FALSE")]
    [InlineData("=1.2.3")]
    public void InvalidSyntaxFailsValidationAndEvaluation(string formula) {
        var sheet = new Worksheet();
        Assert.False(sheet.IsFormulaValid(formula));
        sheet.SetCell(0, 2, formula);
        Assert.Equal("#ERROR!", sheet.GetCell(0, 2).Value);
    }

    [Theory]
    [InlineData(double.NaN)]
    [InlineData(double.PositiveInfinity)]
    [InlineData(double.NegativeInfinity)]
    public void NonFiniteInputsAreErrors(double input) {
        Assert.Equal("#ERROR!", Evaluate("=A1", (_, _, _) => FormulaValue.Numeric(input)));
    }

    [Fact]
    public void TextAndNumberFormattingAreCultureIndependent() {
        var original = CultureInfo.CurrentCulture;
        try {
            CultureInfo.CurrentCulture = new CultureInfo("de-DE");
            Assert.Equal("x3.14", Evaluate("=\"x\"&3.14"));
        }
        finally {
            CultureInfo.CurrentCulture = original;
        }
    }

    [Fact]
    public void WorksheetPreservesTypesAndIgnoresQuotedRanges() {
        var sheet = new Worksheet();
        sheet.SetCell(1, 1, "=\"B1:B5 \"\"B2\"\"\"&A1");
        Assert.Single(sheet.Cells);
        Assert.Empty(sheet.DependencyGraph.GetDependents(0, 1));
        sheet.SetCell(0, 0, "'001");
        Assert.Equal("B1:B5 \"B2\"001", sheet.GetCell(1, 1).Value);
        sheet.SetCell(0, 1, "=A1");
        Assert.Equal("001", sheet.GetCell(0, 1).Value);
        sheet.SetCell(0, 0, "true");
        Assert.Equal(true, sheet.GetCell(0, 1).Value);
        sheet.SetCell(0, 2, "=SUM(A1:B2)");
        Assert.Equal(0.0, sheet.GetCell(0, 2).Value);
        sheet.SetCell(0, 0, "=1/0");
        Assert.Equal("#ERROR!", sheet.GetCell(1, 1).Value);
    }
}
