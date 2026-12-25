namespace MySheets.Core.Common;

public class CellEditAction : IUndoableAction {
    private readonly Action<string> _updateAction;
    private string _oldValue;
    private string _newValue;

    public CellEditAction(string oldValue, string newValue, Action<string> updateAction) {
        _oldValue = oldValue;
        _newValue = newValue;
        _updateAction = updateAction;
    }

    internal void RenameSheetReferences(string oldName, string newName) {
        if (_oldValue.StartsWith('=')) _oldValue = CellReferenceUtility.RenameSheetReferences(_oldValue, oldName, newName);
        if (_newValue.StartsWith('=')) _newValue = CellReferenceUtility.RenameSheetReferences(_newValue, oldName, newName);
    }

    public void Execute() => _updateAction(_newValue);
    public void Undo() => _updateAction(_oldValue);
}
