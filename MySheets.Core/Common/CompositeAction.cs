namespace MySheets.Core.Common;

public class CompositeAction : IUndoableAction {
    private readonly List<IUndoableAction> _actions = new();

    internal IEnumerable<IUndoableAction> Actions => _actions;

    public bool HasActions => _actions.Count > 0;

    public void Add(IUndoableAction action) {
        _actions.Add(action);
    }

    public void Execute() {
        foreach (var action in _actions) {
            action.Execute();
        }
    }

    public void Undo() {
        for (int i = _actions.Count - 1; i >= 0; i--) {
            _actions[i].Undo();
        }
    }
}
