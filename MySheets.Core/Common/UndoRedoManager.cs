namespace MySheets.Core.Common;

public class UndoRedoManager {
    private readonly LinkedList<IUndoableAction> _undoStack = new();
    private readonly LinkedList<IUndoableAction> _redoStack = new();
    private readonly int _capacity;
    private CompositeAction? _currentGroup;
    private bool _isPerformingAction;

    public event EventHandler? StateChanged;

    public UndoRedoManager(int capacity = 10) {
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(capacity);
        _capacity = capacity;
    }

    public bool CanUndo => _undoStack.Count > 0;
    public bool CanRedo => _redoStack.Count > 0;

    /// <summary>Records everything <paramref name="edit"/> changes as one undo step.</summary>
    public void Group(Action edit) {
        if (_currentGroup != null) {
            edit();
            return;
        }

        var group = _currentGroup = new CompositeAction();
        try {
            edit();
        }
        finally {
            _currentGroup = null;
            if (group.Actions.Count > 0) Record(group);
        }
    }

    /// <summary>Records an edit that the caller applies itself. Only redo executes it.</summary>
    public void Record(IUndoableAction action) {
        if (_isPerformingAction) return;

        if (_currentGroup != null) {
            _currentGroup.Actions.Add(action);
            return;
        }

        _redoStack.Clear();
        _undoStack.AddLast(action);
        if (_undoStack.Count > _capacity) _undoStack.RemoveFirst();
        StateChanged?.Invoke(this, EventArgs.Empty);
    }

    public void RenameSheetReferences(string oldName, string newName) {
        var edits = _undoStack.Concat(_redoStack)
            .SelectMany(action => action is CompositeAction group ? group.Actions : [action])
            .OfType<CellEditAction>();
        foreach (var edit in edits) edit.RenameSheetReferences(oldName, newName);
    }

    public void Undo() => Transfer(_undoStack, _redoStack, action => action.Undo());

    public void Redo() => Transfer(_redoStack, _undoStack, action => action.Execute());

    private void Transfer(LinkedList<IUndoableAction> source, LinkedList<IUndoableAction> destination,
        Action<IUndoableAction> apply) {
        if (_isPerformingAction || source.Last is not { } node) return;

        _isPerformingAction = true;
        try {
            apply(node.Value);
            source.RemoveLast();
            destination.AddLast(node);
        }
        finally {
            _isPerformingAction = false;
            StateChanged?.Invoke(this, EventArgs.Empty);
        }
    }
}
