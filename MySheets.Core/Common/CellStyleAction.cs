namespace MySheets.Core.Common;

public class CellStyleAction<T> : IUndoableAction {
    private readonly Action<T> _updateAction;
    private readonly T _oldValue;
    private readonly T _newValue;

    public CellStyleAction(T oldValue, T newValue, Action<T> updateAction) {
        _oldValue = oldValue;
        _newValue = newValue;
        _updateAction = updateAction;
    }

    public void Execute() => _updateAction(_newValue);
    public void Undo() => _updateAction(_oldValue);
}
