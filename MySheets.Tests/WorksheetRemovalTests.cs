using MySheets.Core.Domain;

namespace MySheets.Tests;

public class WorksheetRemovalTests {
    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void DependentsRecalculateWhenTheirInputIsRemoved(bool removeRow) {
        var sheet = new Worksheet();
        sheet.SetCell(49, 24, "88");
        sheet.SetCell(0, 0, "=Y50+1");
        sheet.SetCell(0, 1, "=A1*2");
        var changed = new List<(int, int)>();
        sheet.CellStateChanged += (row, col) => changed.Add((row, col));

        if (removeRow) sheet.RemoveRow(49);
        else sheet.RemoveColumn(24);

        Assert.Equal(1.0, sheet.GetCell(0, 0).Value);
        Assert.Equal(2.0, sheet.GetCell(0, 1).Value);
        Assert.Equal([(0, 0), (0, 1)], changed);
    }

    [Fact]
    public void RemovedInputsStayLinkedWhenEnteredAgain() {
        var sheet = new Worksheet();
        sheet.SetCell(1, 0, "5");
        sheet.SetCell(0, 0, "=A2+1");

        sheet.RemoveRow(1);
        sheet.SetCell(1, 0, "7");

        Assert.Equal(8.0, sheet.GetCell(0, 0).Value);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void DependentOfSeveralRemovedCellsIsNotifiedOnce(bool removeRow) {
        var sheet = new Worksheet();
        var (row, col) = removeRow ? (1, 0) : (0, 1);
        sheet.SetCell(1, 1, "4");
        sheet.SetCell(row, col, "3");
        sheet.SetCell(5, 5, removeRow ? "=SUM(A2:B2)" : "=SUM(B1:B2)");
        var changed = new List<(int, int)>();
        sheet.CellStateChanged += (r, c) => changed.Add((r, c));

        if (removeRow) sheet.RemoveRow(1);
        else sheet.RemoveColumn(1);

        Assert.Equal(0.0, sheet.GetCell(5, 5).Value);
        Assert.Equal((5, 5), Assert.Single(changed));
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void RemovedFormulaNoLongerTracksItsFormerInputs(bool removeRow) {
        var sheet = new Worksheet();
        sheet.SetCell(0, 0, "1");
        sheet.SetCell(1, 1, "=A1+1");
        sheet.SetCell(2, 2, "=B2+1");

        if (removeRow) sheet.RemoveRow(1);
        else sheet.RemoveColumn(1);
        sheet.SetCell(0, 0, "10");

        Assert.Empty(sheet.DependencyGraph.GetDependents(0, 0));
        Assert.Equal(1.0, sheet.GetCell(2, 2).Value);
        Assert.Equal(2, sheet.ActiveCellCount);
    }

    [Fact]
    public void RemovingFormulasThatDependOnEachOtherLeavesNoEdges() {
        var sheet = new Worksheet();
        sheet.SetCell(1, 0, "=C1");
        sheet.SetCell(1, 1, "=A2+C1");

        sheet.RemoveRow(1);
        sheet.SetCell(0, 2, "3");

        Assert.Empty(sheet.DependencyGraph.GetDependents(0, 2));
        Assert.Empty(sheet.DependencyGraph.GetDependents(1, 0));
        Assert.Equal(1, sheet.ActiveCellCount);
    }

    [Theory]
    // The second formula is the one rejected as cyclic; remove either participant.
    [InlineData(0, 1)]
    [InlineData(1, 0)]
    public void CyclicCellRecoversWhenAParticipantIsRemoved(int removedRow, int survivingRow) {
        var sheet = new Worksheet();
        sheet.SetCell(0, 0, "=B2+1");
        sheet.SetCell(1, 1, "=A1+1");
        sheet.SetCell(4, 4, survivingRow == 0 ? "=A1*10" : "=B2*10");
        Assert.Equal("#CYCLE!", sheet.GetCell(4, 4).Value);

        sheet.RemoveRow(removedRow);

        Assert.Equal(1.0, sheet.GetCell(survivingRow, survivingRow).Value);
        Assert.Equal(10.0, sheet.GetCell(4, 4).Value);
    }

    [Fact]
    public void CyclicCellRecoversWhenAColumnBreaksTheCycle() {
        var sheet = new Worksheet();
        sheet.SetCell(0, 0, "=B1+1");
        sheet.SetCell(0, 1, "=C1+1");
        sheet.SetCell(0, 2, "=A1+1");

        sheet.RemoveColumn(1);

        Assert.Equal(1.0, sheet.GetCell(0, 0).Value);
        Assert.Equal(2.0, sheet.GetCell(0, 2).Value);
    }

    [Fact]
    public void RemovedCyclicCellIsNotRetriedLater() {
        var sheet = new Worksheet();
        sheet.SetCell(1, 0, "=A2");

        sheet.RemoveRow(1);
        sheet.SetCell(0, 0, "1");

        Assert.Equal(1, sheet.ActiveCellCount);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void RemovedCellsAreNotExportedOrResurrected(bool removeRow) {
        var sheet = new Worksheet();
        sheet.SetCell(1, 1, "=1+1");
        var removed = sheet.GetCell(1, 1);
        removed.IsBold = true;
        removed.BackgroundColor = "#FF0000";
        sheet.SetCell(0, 0, "kept");

        if (removeRow) sheet.RemoveRow(1);
        else sheet.RemoveColumn(1);

        Assert.Equal("kept", Assert.Single(sheet.Cells).Expression);
        Assert.Equal(1, sheet.ActiveCellCount);
        var fresh = sheet.GetCell(1, 1);
        Assert.NotSame(removed, fresh);
        Assert.Equal(string.Empty, fresh.Expression);
        Assert.Equal(CellType.Text, fresh.Type);
        Assert.False(fresh.IsBold);
        Assert.Equal(CellDefaults.BackgroundColor, fresh.BackgroundColor);
    }

    [Fact]
    public void RemovingAnEmptyRowOrColumnDoesNothing() {
        var sheet = new Worksheet();
        sheet.SetCell(0, 0, "=C3");
        var notifications = 0;
        sheet.CellStateChanged += (_, _) => notifications++;

        sheet.RemoveRow(2);
        sheet.RemoveColumn(2);

        Assert.Equal(1, sheet.ActiveCellCount);
        Assert.Equal(0, notifications);
        Assert.Equal((0, 0), Assert.Single(sheet.DependencyGraph.GetDependents(2, 2)));
    }
}
