using System.Globalization;
using MySheets.Core.Calculation;
using MySheets.Core.Domain;

namespace MySheets.Tests;

public class FormulaOperatorTests {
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
        Assert.Equal(expected, new FormulaEvaluator().Evaluate(formula, _ => null));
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
        Assert.False(new Worksheet().IsFormulaValid(formula));
        Assert.Equal("#ERROR!", new FormulaEvaluator().Evaluate(formula, _ => null));
    }

    [Theory]
    [InlineData(double.NaN)]
    [InlineData(double.PositiveInfinity)]
    [InlineData(double.NegativeInfinity)]
    public void NonFiniteInputsAreErrors(double input) {
        Assert.Equal("#ERROR!", new FormulaEvaluator().Evaluate("=A1", _ => input));
    }

    [Fact]
    public void TextAndNumberFormattingAreCultureIndependent() {
        var original = CultureInfo.CurrentCulture;
        try {
            CultureInfo.CurrentCulture = new CultureInfo("de-DE");
            Assert.Equal("x3.14", new FormulaEvaluator().Evaluate("=\"x\"&3.14", _ => null));
        }
        finally {
            CultureInfo.CurrentCulture = original;
        }
    }

    [Fact]
    public void WorksheetPreservesTypesAndIgnoresQuotedRanges() {
        var sheet = new Worksheet();
        sheet.SetCell(1, 1, "=\"B1:B5 \"\"B2\"\"\"&A1");
        Assert.Equal(1, sheet.ActiveCellCount);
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
