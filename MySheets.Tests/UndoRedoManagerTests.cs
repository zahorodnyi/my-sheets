using MySheets.Core.Common;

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
        history.Execute(edit);
        Assert.Empty(calls);
        Assert.True(history.CanUndo);
        history.Undo();
        Assert.True(history.CanRedo);
        history.Redo();
        Assert.Equal(["old", "new"], calls);
        history.Undo();
        history.Execute(edit);
        Assert.False(history.CanRedo);
    }

    [Fact]
    public void GroupUndoesInReverseAndRedoesInOrder() {
        var history = new UndoRedoManager();
        var calls = new List<int>();
        history.StartGroup();
        history.Execute(new CellStyleAction<int>(1, 2, calls.Add));
        history.Execute(new CellStyleAction<int>(3, 4, calls.Add));
        history.EndGroup();
        history.Undo();
        Assert.False(history.CanUndo);
        history.Redo();
        Assert.Equal([3, 1, 2, 4], calls);
    }

    [Fact]
    public void CapacityEvictsOldestEdit() {
        var history = new UndoRedoManager(1);
        var calls = new List<string>();
        history.Execute(new CellEditAction("a", "b", calls.Add));
        history.Execute(new CellEditAction("b", "c", calls.Add));
        history.Undo();
        history.Undo();
        Assert.Equal(["b"], calls);
    }
}
