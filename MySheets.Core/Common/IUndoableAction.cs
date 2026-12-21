namespace MySheets.Core.Common;

public interface IUndoableAction {
    void Execute();
    void Undo();
}
