using MySheets.Core.Domain;

namespace MySheets.Tests;

public class ConditionalAggregateTests {
    [Theory]
    [InlineData("=COUNT(B1)")]
    [InlineData("=COUNTA(B1:B2)")]
    [InlineData("=COUNTIF(B1:B2,1)")]
    [InlineData("=SUMIF(B1:B2,1)")]
    public void CyclesPropagateAndRecoverInEitherEditOrder(string formula) {
        foreach (bool formulaFirst in new[] { true, false }) {
            var sheet = new Worksheet();
            if (formulaFirst) sheet.SetCell(0, 0, formula);
            sheet.SetCell(0, 1, "=A1");
            if (!formulaFirst) sheet.SetCell(0, 0, formula);

            Assert.Equal("#CYCLE!", sheet.GetCell(0, 0).Value);
            Assert.Equal("#CYCLE!", sheet.GetCell(0, 1).Value);
            sheet.SetCell(0, 1, "1");
            Assert.Equal(1d, sheet.GetCell(0, 0).Value);
        }
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void UnmatchedSumCellsPropagateOnlyCycles(bool sumFirst) {
        const string formula = """=SUMIF(C1:C2,">5",B1:B2)""";
        var sheet = new Worksheet();
        sheet.SetCell(0, 2, "1");
        if (sumFirst) sheet.SetCell(0, 0, formula);
        sheet.SetCell(0, 1, "=A1");
        if (!sumFirst) sheet.SetCell(0, 0, formula);

        Assert.Equal("#CYCLE!", sheet.GetCell(0, 0).Value);
        Assert.Equal("#CYCLE!", sheet.GetCell(0, 1).Value);
        sheet.SetCell(0, 1, "=1/0");
        Assert.Equal(0d, sheet.GetCell(0, 0).Value);
        sheet.SetCell(0, 2, "6");
        Assert.Equal("#ERROR!", sheet.GetCell(0, 0).Value);
    }

    [Fact]
    public void NumericFilterSkipsNumericTextAndBooleans() {
        var sheet = new Worksheet();
        sheet.SetCell(0, 0, "'20");
        sheet.SetCell(1, 0, "TRUE");
        sheet.SetCell(0, 1, """=COUNTIF(A1:A2,">10")""");
        Assert.Equal(0d, sheet.GetCell(0, 1).Value);
    }

    [Theory]
    [InlineData("=COUNT(A1:A7)", 2.0)]
    [InlineData("=COUNTA(A1:A7)", 6.0)]
    [InlineData("=count(A1:A7,1+1,TRUE,\"10\",A6)", 5.0)]
    [InlineData("=counta(A1:A7,1+1,TRUE,\"10\",A6)", 9.0)]
    [InlineData("=COUNT(A2)", 0.0)]
    [InlineData("=COUNT(A3)", 0.0)]
    [InlineData("=COUNT(TRUE)", 1.0)]
    [InlineData("=COUNT(\"10\")", 1.0)]
    [InlineData("=COUNT(FALSE,\"x\",\"\",1/0)", 1.0)]
    [InlineData("=COUNTA(A6)", 0.0)]
    [InlineData("=COUNTA(A7)", 1.0)]
    [InlineData("=COUNTA(\"\")", 1.0)]
    [InlineData("=COUNTA(A4,1/0,FALSE)", 3.0)]
    public void CountsHandleErrorsBooleansAndText(string formula, double expected) {
        var sheet = new Worksheet();
        sheet.SetCell(0, 0, "5");
        sheet.SetCell(1, 0, "TRUE");
        sheet.SetCell(2, 0, "'10");
        sheet.SetCell(3, 0, "=1/0");
        sheet.SetCell(4, 0, "=2-2");
        sheet.SetCell(6, 0, "=\"\"");
        sheet.SetCell(0, 1, formula);
        Assert.Equal(expected, sheet.GetCell(0, 1).Value);
        Assert.Equal(7, sheet.Cells.Count());
    }

    [Fact]
    public void CountAIncludesApostropheTextUntilTheCellIsCleared() {
        var sheet = new Worksheet();
        sheet.SetCell(0, 0, "'");
        sheet.SetCell(0, 1, "=COUNTA(A1:A2)");
        Assert.Equal(1.0, sheet.GetCell(0, 1).Value);
        sheet.SetCell(0, 0, "");
        Assert.Equal(0.0, sheet.GetCell(0, 1).Value);
    }

    [Theory]
    [InlineData("10", 1, 10)]
    [InlineData("TRUE", 1, 0)]
    [InlineData("FALSE", 0, 0)]
    [InlineData("\"food\"", 2, 0)]
    [InlineData("\"\"", 2, 0)]
    [InlineData("\"<>\"", 7, 35)]
    [InlineData("\">10\"", 1, 20)]
    [InlineData("\">=10\"", 2, 30)]
    [InlineData("\"<10\"", 1, 5)]
    [InlineData("\"<=10\"", 2, 15)]
    [InlineData("\"<>10\"", 6, 25)]
    [InlineData("\"=10\"", 1, 10)]
    [InlineData("\"=Food\"", 2, 0)]
    [InlineData("\"<>Food\"", 5, 35)]
    [InlineData("\">\"&A2", 1, 20)]
    [InlineData("A3", 1, 20)]
    [InlineData("\"NoMatch\"", 0, 0)]
    public void CriteriaApplyToCountsAndSums(string criterion, double count, double sum) {
        var sheet = new Worksheet();
        string[] data = ["5", "10", "20", "Food", "FOOD", "Travel", "TRUE", "=\"\""];
        for (int row = 0; row < data.Length; row++) sheet.SetCell(row, 0, data[row]);
        sheet.SetCell(0, 1, $"=countif(A1:A9,{criterion})");
        sheet.SetCell(1, 1, $"=sumif(A1:A9,{criterion})");
        Assert.Equal(count, sheet.GetCell(0, 1).Value);
        Assert.Equal(sum, sheet.GetCell(1, 1).Value);
    }

    [Fact]
    public void SmallerSumRangeExpandsInBothDimensionsAndTracksChanges() {
        var sheet = new Worksheet();
        sheet.SetCell(0, 5, "=IF(TRUE,SUMIF($B$2:A1,F2,$C$3:C3),0)");
        Assert.Single(sheet.Cells);
        Assert.Equal((sheet, 0, 5), Assert.Single(sheet.DependencyGraph.GetDependents(3, 3)));
        sheet.SetCell(1, 5, "food");
        sheet.SetCell(0, 0, "Food");
        sheet.SetCell(1, 1, "FOOD");
        sheet.SetCell(2, 2, "10");
        sheet.SetCell(3, 3, "25");
        sheet.SetCell(2, 3, "=1/0");
        Assert.Equal(35.0, sheet.GetCell(0, 5).Value);
        sheet.SetCell(3, 3, "30");
        Assert.Equal(40.0, sheet.GetCell(0, 5).Value);
        sheet.SetCell(1, 1, "Travel");
        Assert.Equal(10.0, sheet.GetCell(0, 5).Value);
        sheet.SetCell(1, 5, "Travel");
        Assert.Equal(30.0, sheet.GetCell(0, 5).Value);
        sheet.SetCell(0, 5, "0");
        Assert.Empty(sheet.DependencyGraph.GetDependents(3, 3));
    }

    [Fact]
    public void LargerSumRangeUsesOnlyTheMatchingRectangle() {
        var sheet = new Worksheet();
        sheet.SetCell(0, 0, "1");
        sheet.SetCell(0, 1, "2");
        sheet.SetCell(1, 1, "=SUMIF(A1:A1,1,B1:B2)");
        Assert.Equal(2.0, sheet.GetCell(1, 1).Value);
    }

    [Fact]
    public void EffectiveRangeParticipatesInCycleDetection() {
        var sheet = new Worksheet();
        sheet.SetCell(2, 1, "=SUMIF(A1:A3,1,B1:B1)");
        Assert.Equal("#CYCLE!", sheet.GetCell(2, 1).Value);
    }

    [Theory]
    [InlineData("=COUNT()")]
    [InlineData("=COUNTA()")]
    [InlineData("=COUNTIF(A1,1)")]
    [InlineData("=COUNTIF(A1:A3)")]
    [InlineData("=COUNTIF(A1:A3,1,2)")]
    [InlineData("=COUNTIF(A1:A3,B1:B3)")]
    [InlineData("=SUMIF(1,2)")]
    [InlineData("=SUMIF(A1:A2,1,B1)")]
    [InlineData("=SUMIF(A1:A2,1,B1:B2,1)")]
    [InlineData("=SUMIF(A1:A2,1,B2147483647:B2147483647)")]
    public void RequiresCorrectArgumentTypesAndCount(string formula) {
        var sheet = new Worksheet();
        Assert.False(sheet.IsFormulaValid(formula));
        sheet.SetCell(0, 2, formula);
        Assert.Equal("#ERROR!", sheet.GetCell(0, 2).Value);
    }
}
