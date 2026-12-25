namespace MySheets.Core.Common;

public class UndoRedoManager {
    private readonly LinkedList<IUndoableAction> _undoStack = new();
    private readonly LinkedList<IUndoableAction> _redoStack = new();
    private readonly int _capacity;
    private bool _isPerformingAction;

    private CompositeAction? _currentGroup;

    public event EventHandler? StateChanged;

    public UndoRedoManager(int capacity = 10) {
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(capacity);
        _capacity = capacity;
    }

    public bool CanUndo => _undoStack.Count > 0;
    public bool CanRedo => _redoStack.Count > 0;

    public void StartGroup() {
        if (_currentGroup == null) {
            _currentGroup = new CompositeAction();
        }
    }

    public void EndGroup() {
        if (_currentGroup != null) {
            var group = _currentGroup;
            _currentGroup = null;

            if (group.HasActions) {
                Execute(group);
            }
        }
    }

    // The caller has already applied the edit. Only redo should replay it.
    public void Execute(IUndoableAction action) {
        if (_isPerformingAction) return;

        if (_currentGroup != null) {
            _currentGroup.Add(action);
            return;
        }

        _redoStack.Clear();
        _undoStack.AddLast(action);

        if (_undoStack.Count > _capacity) {
            _undoStack.RemoveFirst();
        }

        StateChanged?.Invoke(this, EventArgs.Empty);
    }

    public void RenameSheetReferences(string oldName, string newName) {
        void Update(IUndoableAction action) {
            if (action is CellEditAction edit) edit.RenameSheetReferences(oldName, newName);
            if (action is CompositeAction group) {
                foreach (var item in group.Actions) Update(item);
            }
        }

        foreach (var action in _undoStack.Concat(_redoStack)) Update(action);
        if (_currentGroup != null) Update(_currentGroup);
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
