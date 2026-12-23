using MySheets.Core.Calculation;
using MySheets.Core.Domain;

namespace MySheets.Tests;

public class WorksheetRegressionTests {
    [Theory]
    [InlineData("=-A1", -3)]
    [InlineData("=-(2+3)", -5)]
    [InlineData("=SUM(-A1,5)", 2)]
    [InlineData("=2*-(-A1+1)", 4)]
    [InlineData("=SUM(A1:A2,MAX(A1:A2,4))", 7)]
    public void EvaluatesUnaryOperatorsAndNestedRanges(string formula, double expected) {
        var sheet = new Worksheet();
        sheet.SetCell(0, 0, "3");
        sheet.SetCell(0, 1, formula);
        Assert.Equal(expected, sheet.GetCell(0, 1).Value);
    }

    [Theory]
    [InlineData("=1@")]
    [InlineData("=A0")]
    [InlineData("=SUM()")]
    [InlineData("=10+")]
    [InlineData("=(2+3")]
    [InlineData("=UNKNOWN(1)")]
    [InlineData("=SUM(1,)")]
    [InlineData("=1 2")]
    public void InvalidSyntaxIsRejectedAndProducesError(string formula) {
        var sheet = new Worksheet();
        Assert.False(sheet.IsFormulaValid(formula));
        sheet.SetCell(0, 0, formula);
        Assert.Equal("#ERROR!", sheet.GetCell(0, 0).Value);
    }

    [Fact]
    public void ValidationDoesNotEvaluateReferences() {
        var sheet = new Worksheet();
        Assert.True(sheet.IsFormulaValid("=1/(A1-1)"));
        Assert.Equal(0, sheet.ActiveCellCount);
    }

    [Theory]
    [InlineData("=1/0", "#ERROR!")]
    [InlineData("=A1", "#CYCLE!")]
    public void ErrorsPropagateThroughRangesAndOperators(string formula, string error) {
        var sheet = new Worksheet();
        sheet.SetCell(0, 0, formula);
        sheet.SetCell(0, 1, "=2+SUM(1,A1:A3,5)");
        sheet.SetCell(0, 2, "=-B1");
        Assert.Equal(error, sheet.GetCell(0, 2).Value);
        sheet.SetCell(0, 0, "1");
        Assert.Equal(-9.0, sheet.GetCell(0, 2).Value);
    }

    [Fact]
    public void EmptyInputsStaySparseAndRemainLinked() {
        var sheet = new Worksheet();
        sheet.SetCell(0, 0, "=SUM(B1:B1000)+Z20");
        Assert.Equal(1, sheet.ActiveCellCount);
        sheet.SetCell(999, 1, "4");
        Assert.Equal(4.0, sheet.GetCell(0, 0).Value);
        Assert.Equal(2, sheet.ActiveCellCount);
    }

    [Fact]
    public void EmptyRangeCellsStaySparseAndRecalculateWhenFilled() {
        var sheet = new Worksheet();
        sheet.SetCell(0, 0, "=AVERAGE(B1:B1000)");
        Assert.Equal("#ERROR!", sheet.GetCell(0, 0).Value);
        Assert.Equal(1, sheet.ActiveCellCount);
        sheet.SetCell(999, 1, "4");
        Assert.Equal(4.0, sheet.GetCell(0, 0).Value);
        sheet.SetCell(999, 1, "");
        Assert.Equal("#ERROR!", sheet.GetCell(0, 0).Value);
        Assert.Equal(2, sheet.ActiveCellCount);
    }

    [Fact]
    public void UnequalDiamondPathsNotifyOnlyOnceWithFinalValue() {
        var sheet = new Worksheet();
        sheet.SetCell(0, 3, "=A1+C1");
        sheet.SetCell(0, 1, "=A1*2");
        sheet.SetCell(0, 2, "=B1+1");
        var results = new List<object?>();
        sheet.CellStateChanged += (row, col) => {
            if (col == 3) results.Add(sheet.GetCell(row, col).Value);
        };
        sheet.SetCell(0, 0, "5");
        Assert.Equal(16.0, Assert.Single(results));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void CycleDropsPartialEdgesAndRecoversDownstreamCells(bool reverse) {
        var sheet = new Worksheet();
        if (reverse) sheet.SetCell(0, 3, "=B1+1");
        sheet.SetCell(0, 0, "=B1+1");
        sheet.SetCell(0, 1, "=C1+1");
        sheet.SetCell(0, 2, "=E1+A1");
        if (!reverse) sheet.SetCell(0, 3, "=B1+1");
        Assert.Empty(sheet.DependencyGraph.GetDependents(0, 4));
        Assert.All(sheet.Cells, cell => Assert.Equal("#CYCLE!", cell.Value));
        sheet.SetCell(0, 0, "2");
        Assert.Equal(4.0, sheet.GetCell(0, 3).Value);
        sheet.SetCell(0, 4, "1");
        Assert.Equal(5.0, sheet.GetCell(0, 3).Value);
    }

    [Fact]
    public void DependentsAreSnapshots() {
        var graph = new DependencyGraph();
        graph.TryAddDependency(0, 0, 1, 1, out _);
        var snapshot = graph.GetDependents(1, 1);
        graph.ClearDependencies(0, 0);
        Assert.Equal((0, 0), Assert.Single(snapshot));
        Assert.Empty(graph.GetDependents(1, 1));
    }
}
