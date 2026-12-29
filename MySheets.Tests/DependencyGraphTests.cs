using MySheets.Core.Calculation;
using MySheets.Core.Domain;

namespace MySheets.Tests;

public class DependencyGraphTests {
    private readonly Worksheet _sheet = new();
    private DependencyGraph Graph => _sheet.DependencyGraph;

    [Fact]
    public void TracksMultipleDependentsAndEmptyNodes() {
        Assert.True(Graph.TryAddDependency(0, 0, (_sheet, 2, 3)));
        Assert.True(Graph.TryAddDependency(10000, 20000, (_sheet, 2, 3)));

        var dependents = Graph.GetDependents(2, 3);
        Assert.Equal(2, dependents.Length);
        Assert.Contains((_sheet, 0, 0), dependents);
        Assert.Contains((_sheet, 10000, 20000), dependents);
        Assert.Empty(Graph.GetDependents(0, 0));
        Assert.Empty(Graph.GetDependents(3, 2));
    }

    [Theory]
    [InlineData(1)]
    [InlineData(2)]
    [InlineData(3)]
    [InlineData(4)]
    [InlineData(20)]
    [InlineData(10000)]
    public void RejectsOnlyTheEdgeClosingAChain(int length) {
        for (int row = 1; row < length; row++) {
            Assert.True(Graph.TryAddDependency(row, 0, (_sheet, row - 1, 0)));
        }

        Assert.False(Graph.TryAddDependency(0, 0, (_sheet, length - 1, 0)));
        Assert.Empty(Graph.GetDependents(length - 1, 0));
    }

    [Fact]
    public void RejectsLoopWithinALongerChain() {
        Assert.True(Graph.TryAddDependency(1, 0, (_sheet, 2, 0)));
        Assert.True(Graph.TryAddDependency(2, 0, (_sheet, 3, 0)));
        Assert.True(Graph.TryAddDependency(3, 0, (_sheet, 4, 0)));
        Assert.False(Graph.TryAddDependency(4, 0, (_sheet, 2, 0)));
        Assert.False(Graph.TryAddDependency(4, 0, (_sheet, 1, 0)));
    }

    [Fact]
    public void SharedInputsInADiamondDoNotFormACycle() {
        Assert.True(Graph.TryAddDependency(1, 0, (_sheet, 0, 0)));
        Assert.True(Graph.TryAddDependency(2, 0, (_sheet, 0, 0)));
        Assert.True(Graph.TryAddDependency(3, 0, (_sheet, 1, 0)));
        Assert.True(Graph.TryAddDependency(3, 0, (_sheet, 2, 0)));
        Assert.True(Graph.TryAddDependency(5, 0, (_sheet, 4, 0)));
        Assert.True(Graph.TryAddDependency(4, 0, (_sheet, 3, 0)));
        Assert.False(Graph.TryAddDependency(0, 0, (_sheet, 5, 0)));
    }

    [Fact]
    public void EqualCoordinatesOnDifferentSheetsAreDistinct() {
        var other = new Worksheet();
        Assert.True(Graph.TryAddDependency(0, 0, (other, 0, 0)));
        Assert.False(other.DependencyGraph.TryAddDependency(0, 0, (_sheet, 0, 0)));
        Assert.Empty(Graph.GetDependents(0, 0));
        Assert.Equal((_sheet, 0, 0), Assert.Single(other.DependencyGraph.GetDependents(0, 0)));
    }

    [Fact]
    public void DuplicateReferencesShareOneEdgeButEachContributesToTheResult() {
        var sheet = new Workbook().AddSheet();
        sheet.SetCell(0, 1, "=A1+SHEET1!A1+SUM(A1:A1)");
        sheet.SetCell(0, 0, "2");
        Assert.Equal(6d, sheet.GetCell(0, 1).Value);
        Assert.Equal((sheet, 0, 1), Assert.Single(sheet.DependencyGraph.GetDependents(0, 0)));
    }

    [Fact]
    public void ClearRemovesAllInputsAndPreservesPeers() {
        for (int row = 0; row < 100; row++) {
            Assert.True(Graph.TryAddDependency(row, 0, (_sheet, 100, 0)));
            Assert.True(Graph.TryAddDependency(101, 0, (_sheet, row, 0)));
        }
        Assert.Equal(100, Graph.GetDependents(100, 0).Length);
        Graph.ClearDependencies(101, 0);
        for (int row = 0; row < 100; row++) Assert.Empty(Graph.GetDependents(row, 0));
        Assert.Equal(100, Graph.GetDependents(100, 0).Length);
    }

    [Fact]
    public void ClearingAnEdgeAllowsReversalAndReuse() {
        Assert.True(Graph.TryAddDependency(1, 0, (_sheet, 2, 0)));
        Assert.False(Graph.TryAddDependency(2, 0, (_sheet, 1, 0)));
        Graph.ClearDependencies(1, 0);
        Graph.ClearDependencies(1, 0);
        Assert.True(Graph.TryAddDependency(2, 0, (_sheet, 1, 0)));
        Graph.ClearDependencies(2, 0);
        Assert.True(Graph.TryAddDependency(1, 0, (_sheet, 2, 0)));
        Assert.Single(Graph.GetDependents(2, 0));
    }

    [Fact]
    public void DependentsAreSnapshots() {
        Graph.TryAddDependency(0, 0, (_sheet, 1, 1));
        var snapshot = Graph.GetDependents(1, 1);
        Graph.ClearDependencies(0, 0);
        Assert.Equal((_sheet, 0, 0), Assert.Single(snapshot));
        Assert.Empty(Graph.GetDependents(1, 1));
    }
}
