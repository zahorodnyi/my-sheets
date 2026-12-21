namespace MySheets.Core.Common;

public class CellEditAction : IUndoableAction {
    private readonly Action<string> _updateAction;
    private readonly string _oldValue;
    private readonly string _newValue;

    public CellEditAction(string oldValue, string newValue, Action<string> updateAction) {
        _oldValue = oldValue;
        _newValue = newValue;
        _updateAction = updateAction;
    }

    public void Execute() => _updateAction(_newValue);
    public void Undo() => _updateAction(_oldValue);
}
