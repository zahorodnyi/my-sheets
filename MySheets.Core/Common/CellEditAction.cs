namespace MySheets.Core.Common;

public class CellEditAction(string oldValue, string newValue, Action<string> apply) : IUndoableAction {
    internal void RenameSheetReferences(string oldName, string newName) {
        oldValue = Rename(oldValue);
        newValue = Rename(newValue);

        string Rename(string value) =>
            value.StartsWith('=') ? CellReferenceUtility.RenameSheetReferences(value, oldName, newName) : value;
    }

    public void Execute() => apply(newValue);
    public void Undo() => apply(oldValue);
}
