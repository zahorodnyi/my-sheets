namespace MySheets.Core.Common;

public class CellStyleAction<T>(T oldValue, T newValue, Action<T> apply) : IUndoableAction {
    public void Execute() => apply(newValue);
    public void Undo() => apply(oldValue);
}
