using MySheets.Core.Common;
using MySheets.UI.ViewModels.SheetEditor;

namespace MySheets.Tests;

public class UndoRedoManagerTests {
    [Theory]
    [InlineData(0)]
    [InlineData(-1)]
    public void CapacityMustBePositive(int capacity) =>
        Assert.Throws<ArgumentOutOfRangeException>("capacity", () => new UndoRedoManager(capacity));

    [Fact]
    public void RecordingAnAppliedEditDoesNotReplayItAndClearsRedo() {
        var history = new UndoRedoManager();
        var calls = new List<string>();
        var edit = new CellEditAction("old", "new", calls.Add);
        history.Record(edit);
        Assert.Empty(calls);
        Assert.True(history.CanUndo);
        history.Undo();
        Assert.True(history.CanRedo);
        history.Redo();
        Assert.Equal(["old", "new"], calls);
        history.Undo();
        history.Record(edit);
        Assert.False(history.CanRedo);
    }

    [Fact]
    public void GroupUndoesInReverseAndRedoesInOrder() {
        var history = new UndoRedoManager();
        var calls = new List<int>();
        history.Group(() => {
            history.Record(new CellStyleAction<int>(1, 2, calls.Add));
            history.Group(() => history.Record(new CellStyleAction<int>(3, 4, calls.Add)));
            history.Record(new CellStyleAction<int>(5, 6, calls.Add));
        });
        history.Undo();
        Assert.False(history.CanUndo);
        history.Redo();
        Assert.Equal([5, 3, 1, 2, 4, 6], calls);
    }

    [Fact]
    public void FailedGroupKeepsItsAppliedEditsAsOneStep() {
        var history = new UndoRedoManager();
        var calls = new List<int>();
        Assert.Throws<InvalidOperationException>(() => history.Group(() => {
            history.Record(new CellStyleAction<int>(1, 2, calls.Add));
            throw new InvalidOperationException();
        }));
        history.Group(() => { });
        history.Undo();
        Assert.False(history.CanUndo);
        Assert.Equal([1], calls);
    }

    [Fact]
    public void CapacityEvictsOldestEdit() {
        var history = new UndoRedoManager(1);
        var calls = new List<string>();
        history.Record(new CellEditAction("a", "b", calls.Add));
        history.Record(new CellEditAction("b", "c", calls.Add));
        history.Undo();
        history.Undo();
        Assert.Equal(["b"], calls);
    }

    [Fact]
    public void SheetKeepsAHundredEdits() {
        var sheet = new SheetViewModel("Sheet");
        var cell = sheet.Rows[0].Cells[0];
        for (int i = 1; i <= 101; i++) cell.Expression = i.ToString();
        while (sheet.History.CanUndo) sheet.Undo();
        Assert.Equal("1", cell.Expression);
    }
}
