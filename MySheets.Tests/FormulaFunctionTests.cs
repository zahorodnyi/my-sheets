using MySheets.Core.Calculation;
using MySheets.Core.Domain;
using static MySheets.Tests.FormulaTestHelper;

namespace MySheets.Tests;

public class FormulaFunctionTests {
    [Theory]
    [InlineData("=AND(A1,TRUE)", true)]
    [InlineData("=OR(A1,FALSE)", false)]
    [InlineData("=AND(A1)", "#ERROR!")]
    [InlineData("=OR(A1)", "#ERROR!")]
    [InlineData("=AND(\"label\",TRUE)", "#ERROR!")]
    [InlineData("=OR(\"label\",FALSE)", "#ERROR!")]
    public void LogicalAggregatesSkipReferencedTextOnly(string formula, object expected) {
        Assert.Equal(expected, Evaluate(formula, (_, _, _) => FormulaValue.String("label")));
    }

    [Theory]
    [InlineData("=if(TRUE,1)", 1.0)]
    [InlineData("=IF(0,10)", false)]
    [InlineData("=IF(-2,\"yes\",\"no\")", "yes")]
    [InlineData("=IF(A1,10,20)", 20.0)]
    [InlineData("=IF(A1=0,0,10/A1)", 0.0)]
    [InlineData("=IF(\"TRUE\",10,20)", "#ERROR!")]
    [InlineData("=IF(1/0,10,20)", "#ERROR!")]
    [InlineData("=IfError(1/0,\"fallback\")", "fallback")]
    [InlineData("=IFERROR(AVERAGE(A1:A2),42)", 42.0)]
    [InlineData("=IFERROR(10^400,5)", 5.0)]
    [InlineData("=IFERROR(\"#ERROR!\",0)", "#ERROR!")]
    [InlineData("=NOT(FALSE)", true)]
    [InlineData("=not(1)", false)]
    [InlineData("=NOT(A1)", true)]
    [InlineData("=NOT(\"x\")", "#ERROR!")]
    [InlineData("=AND(1,TRUE,0)", false)]
    [InlineData("=OR(0,FALSE,-5)", true)]
    [InlineData("=AND(FALSE,1/0)", "#ERROR!")]
    [InlineData("=OR(TRUE,1/0)", "#ERROR!")]
    [InlineData("=ROUND(2.5,0)", 3.0)]
    [InlineData("=ROUND(-2.5,0)", -3.0)]
    [InlineData("=ROUND(1.125,2)", 1.13)]
    [InlineData("=ROUND(0.00000000000000015,16)", 2e-16)]
    [InlineData("=ROUND(1,400)", 1.0)]
    [InlineData("=ROUND(1,-400)", 0.0)]
    [InlineData("=ROUND(1234,-2)", 1200.0)]
    [InlineData("=ROUND(-1250,-2)", -1300.0)]
    [InlineData("=abs(-5)", 5.0)]
    [InlineData("=SQRT(16)", 4.0)]
    [InlineData("=SQRT(-1)", "#ERROR!")]
    [InlineData("=MOD(1,0.1)", 0.0)]
    [InlineData("=MOD(6,-3)", 0.0)]
    [InlineData("=MOD(7,3)", 1.0)]
    [InlineData("=MOD(-7,3)", 2.0)]
    [InlineData("=MOD(7,-3)", -2.0)]
    [InlineData("=MOD(-7,-3)", -1.0)]
    [InlineData("=MOD(7,0)", "#ERROR!")]
    public void EvaluatesLogicAndMath(string formula, object expected) {
        Assert.Equal(expected, Evaluate(formula));
    }

    [Theory]
    [InlineData("=IF(TRUE,42,A1)", 42.0)]
    [InlineData("=IF(FALSE,A1,42)", 42.0)]
    [InlineData("=IF(FALSE,A1)", false)]
    [InlineData("=IFERROR(42,A1)", 42.0)]
    public void UnselectedArgumentsAreNeverResolved(string formula, object expected) {
        Assert.Equal(expected, Evaluate(formula, (_, _, _) => throw new InvalidOperationException()));
    }

    [Theory]
    [InlineData("=IF()")]
    [InlineData("=IF(TRUE)")]
    [InlineData("=IF(TRUE,1,2,3)")]
    [InlineData("=IF(TRUE,1,ROUND(2))")]
    [InlineData("=IF(TRUE,A1:A2,1)")]
    [InlineData("=IFERROR(1)")]
    [InlineData("=IFERROR(1,2,3)")]
    [InlineData("=AND()")]
    [InlineData("=OR()")]
    [InlineData("=NOT(1,2)")]
    [InlineData("=NOT(A1:A2)")]
    [InlineData("=ROUND(1)")]
    [InlineData("=ABS(A1:A2)")]
    [InlineData("=SQRT(1,2)")]
    [InlineData("=MOD(3)")]
    public void InvalidArgumentsFailBeforeEvaluation(string formula) {
        var sheet = new Worksheet();
        Assert.False(sheet.IsFormulaValid(formula));
        sheet.SetCell(0, 2, formula);
        Assert.Equal("#ERROR!", sheet.GetCell(0, 2).Value);
    }

    [Fact]
    public void ReferencesInQuotedBranchesCannotCreateCycles() {
        var sheet = new Worksheet();
        sheet.SetCell(1, 1, "=IF(A1>0, \"A1\", \"B1:B5\")");
        Assert.Equal("B1:B5", sheet.GetCell(1, 1).Value);
        Assert.Equal((sheet, 1, 1), Assert.Single(sheet.DependencyGraph.GetDependents(0, 0)));
        Assert.Empty(sheet.DependencyGraph.GetDependents(0, 1));
        sheet.SetCell(0, 0, "2");
        Assert.Equal("A1", sheet.GetCell(1, 1).Value);
    }

    [Fact]
    public void IfErrorDistinguishesCyclesErrorsAndLiteralTextAcrossCells() {
        var sheet = new Worksheet();
        sheet.SetCell(0, 1, "=IFERROR(A1,42)");
        sheet.SetCell(0, 0, "=A1");
        Assert.Equal("#CYCLE!", sheet.GetCell(0, 1).Value);
        sheet.SetCell(0, 0, "=1/0");
        Assert.Equal(42.0, sheet.GetCell(0, 1).Value);
        sheet.SetCell(0, 0, "=\"#ERROR!\"");
        Assert.Equal("#ERROR!", sheet.GetCell(0, 1).Value);
    }

    [Theory]
    [InlineData("=AND(A1:A5,1)", true, false)]
    [InlineData("=OR(A1:A5,0)", true, false)]
    public void LogicalRangesSkipTextAndBlanksAndPropagateErrors(string formula, bool positive, bool negative) {
        var sheet = new Worksheet();
        sheet.SetCell(0, 0, "label");
        sheet.SetCell(0, 1, formula);
        sheet.SetCell(1, 0, "TRUE");
        sheet.SetCell(2, 0, "4");
        Assert.Equal(positive, sheet.GetCell(0, 1).Value);
        sheet.SetCell(1, 0, "FALSE");
        sheet.SetCell(2, 0, "0");
        Assert.Equal(negative, sheet.GetCell(0, 1).Value);
        sheet.SetCell(4, 0, "=1/0");
        Assert.Equal("#ERROR!", sheet.GetCell(0, 1).Value);
        sheet.SetCell(4, 0, "=A5");
        Assert.Equal("#CYCLE!", sheet.GetCell(0, 1).Value);
    }

    [Theory]
    [InlineData("AND")]
    [InlineData("OR")]
    public void LogicalRangesRequireAtLeastOneLogicalOrNumericValue(string name) {
        var sheet = new Worksheet();
        sheet.SetCell(0, 0, "x");
        sheet.SetCell(0, 1, $"={name}(A1:A2)");
        Assert.Equal("#ERROR!", sheet.GetCell(0, 1).Value);
    }
}
